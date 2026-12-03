import io
import os
import re
import time
import math
import json
import functools
import requests
import pandas as pd
from datetime import datetime, timezone, timedelta
from concurrent.futures import ThreadPoolExecutor
from fastapi import FastAPI, Request, BackgroundTasks
from fastapi.middleware.gzip import GZipMiddleware
from fastapi.responses import FileResponse, Response
from pywebpush import webpush
from pathlib import Path
import engine

try:
    import pypdfium2 as pdfium
except Exception:
    pdfium = None

# Preload Excel & ODF engines on the main thread so worker threads never race on import
try:
    import openpyxl
except Exception:
    pass

try:
    import odf.opendocument
    import odf.table
    import odf.element
    import odf.namespaces
except Exception:
    pass

app = FastAPI()
app.add_middleware(GZipMiddleware, minimum_size=500)
base_dir = Path(__file__).resolve().parent

BANDWIDTH_STATS = {
    "started_at": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
    "routes": {}
}

@app.middleware("http")
async def track_bandwidth_middleware(request: Request, call_next):
    response = await call_next(request)
    try:
        body_size = int(response.headers.get("content-length") or 0)
        path = request.url.path
        if path.startswith("/api/newsletter_page"):
            group = "/api/newsletter_page (Gazette Images)"
        elif path.startswith("/api/newsletter_pdf"):
            group = "/api/newsletter_pdf (Raw PDFs)"
        elif path.startswith("/api/live_scores"):
            group = "/api/live_scores"
        elif path.startswith("/api/epl_scores"):
            group = "/api/epl_scores"
        elif path.startswith("/api/epl_predicted_lineups"):
            group = "/api/epl_predicted_lineups"
        elif path.startswith("/api/standings"):
            group = "/api/standings"
        elif path.startswith("/api/cup_"):
            group = "/api/cup_matches & standings"
        elif path.startswith("/api/squad_analyser"):
            group = "/api/squad_analyser"
        elif path.startswith("/api/player_hub"):
            group = "/api/player_hub"
        elif path.startswith("/api/asterisk"):
            group = "/api/asterisk"
        elif path.startswith("/api/bet_hector"):
            group = "/api/bet_hector"
        elif path in ("/", "/index.html"):
            group = "/ (App HTML Shell)"
        elif path in ("/icon.png", "/badge.png", "/api/logo", "/api/logo_secondary"):
            group = "App Logos & Icons"
        else:
            group = path

        routes = BANDWIDTH_STATS["routes"]
        stat = routes.setdefault(group, {"bytes": 0, "hits": 0})
        stat["bytes"] += body_size
        stat["hits"] += 1
    except Exception:
        pass
    return response

@app.get("/api/bandwidth_report")
def get_bandwidth_report():
    routes = BANDWIDTH_STATS.get("routes", {})
    total_bytes = sum(s["bytes"] for s in routes.values())
    denom = total_bytes if total_bytes > 0 else 1

    def fmt_bytes(b):
        if b >= 1024 ** 3:
            return f"{b / (1024 ** 3):.2f} GB"
        if b >= 1024 ** 2:
            return f"{b / (1024 ** 2):.2f} MB"
        return f"{b / 1024:.1f} KB"

    breakdown = []
    for route_name, data in sorted(routes.items(), key=lambda x: x[1]["bytes"], reverse=True):
        b = data["bytes"]
        hits = data["hits"]
        avg_kb = (b / hits / 1024) if hits > 0 else 0.0
        breakdown.append({
            "endpoint": route_name,
            "bandwidth": fmt_bytes(b),
            "requests": hits,
            "avg_per_request": f"{avg_kb:.1f} KB",
            "share": f"{(b / denom) * 100:.1f}%"
        })

    return {
        "tracking_since": BANDWIDTH_STATS.get("started_at"),
        "total_transferred": fmt_bytes(total_bytes),
        "breakdown": breakdown
    }

assets_folder = base_dir / "Assets"
if not assets_folder.exists():
    assets_folder = base_dir / "assets"

newsletters_folder = base_dir / "Newsletters"
if not newsletters_folder.exists():
    newsletters_folder = base_dir / "newsletters"

# ==========================================
# TTL MEMORY CACHE (MIRRORS STREAMLIT CACHE)
# ==========================================
_MEMORY_CACHE = {}

def ttl_cache(ttl_seconds=60):
    def decorator(func):
        @functools.wraps(func)
        def wrapper(*args, **kwargs):
            key = (func.__name__, args, tuple(sorted(kwargs.items())))
            now = time.time()
            stale_val = None
            if key in _MEMORY_CACHE:
                val, ts = _MEMORY_CACHE[key]
                if now - ts < ttl_seconds:
                    return val
                stale_val = val
            res = func(*args, **kwargs)
            if isinstance(res, pd.DataFrame):
                is_empty_fail = res.empty
            else:
                is_empty_fail = (
                    res is None
                    or (isinstance(res, tuple) and res == (None, None))
                    or (isinstance(res, (list, dict)) and len(res) == 0 and func.__name__ in ("cached_fpl_static", "cached_all_fixtures", "cached_epl_fixtures", "cached_live_event", "cached_entry_event"))
                )
            if is_empty_fail:
                if stale_val is not None:
                    return stale_val
                return res
            if len(_MEMORY_CACHE) > 150:
                cutoff = now - 300
                for k_old, (_, ts_old) in list(_MEMORY_CACHE.items()):
                    if ts_old < cutoff:
                        _MEMORY_CACHE.pop(k_old, None)
                if len(_MEMORY_CACHE) > 200:
                    _MEMORY_CACHE.clear()
            _MEMORY_CACHE[key] = (res, now)
            return res
        return wrapper
    return decorator

# ==========================================
# CONSTANTS, REGISTRIES & PALETTES
# ==========================================
LEAGUE_PRESETS = {
    "CDP (Crème Dellar Prem)": 63,
    "SDM (Segundo Del Mundo)": 320,
    "BDR (Best De La Rest)": 378,
    "LDE (Liger Del Eager)": 240
}

LEAGUE_ID_TO_KEY = {v: k for k, v in LEAGUE_PRESETS.items()}

MANAGER_PINS = {
    "Admin": "1234",
    "Andy": "1234", "Phil": "1235", "James": "1236", "Jimmy": "1237",
    "Greg": "1238", "Nick": "1239", "Foy": "1240", "Hugh": "1241",
    "Bungle": "1242", "Garth": "1243", "Josh": "1244", "Stew": "1245",
    "Sam": "1246", "Ali": "1247", "Crouch": "1248", "Dave": "1249",
    "Duncan": "1250", "Barney": "1251", "Rob": "1252", "Rackett": "1253",
    "Wilson": "1254", "Culley": "1255", "Bobby": "1256", "Tudor": "1257",
    "Adi": "1258", "Lee": "1259", "Jamie": "1260", "Tom": "1261",
    "Ben": "1262", "Will": "1263", "Niall": "1264", "Pete": "1265"
}

MANAGER_LEAGUES = {
    "Admin": 63,
    "Andy": 63, "James": 63, "Jimmy": 63, "Greg": 63, "Nick": 63, "Foy": 63, "Hugh": 63, "Phil": 63,
    "Sam": 320, "Garth": 320, "Bungle": 320, "Dave": 320, "Crouch": 320, "Ali": 320, "Stew": 320, "Josh": 320,
    "Duncan": 378, "Rackett": 378, "Barney": 378, "Rob": 378, "Wilson": 378, "Culley": 378, "Bobby": 378, "Tudor": 378,
    "Adi": 240, "Lee": 240, "Jamie": 240, "Tom": 240, "Ben": 240, "Will": 240, "Niall": 240, "Pete": 240
}

CLUB_PALETTE = {
    "ARS": {"bg": "#EF0107", "text": "#ffffff", "border": "#9C824A"},
    "AVL": {"bg": "#670E36", "text": "#95BFE5", "border": "#95BFE5"},
    "BHA": {"bg": "#0057B8", "text": "#ffffff", "border": "#FFCD00"},
    "BOU": {"bg": "#DA291C", "text": "#ffffff", "border": "#000000"},
    "BRE": {"bg": "#D20000", "text": "#ffffff", "border": "#000000"},
    "CHE": {"bg": "#034694", "text": "#ffffff", "border": "#EE242C"},
    "COV": {"bg": "#59CBE8", "text": "#001838", "border": "#ffffff"},
    "CRY": {"bg": "#1B458F", "text": "#ffffff", "border": "#C4122E"},
    "EVE": {"bg": "#003399", "text": "#ffffff", "border": "#ffffff"},
    "FUL": {"bg": "#ffffff", "text": "#000000", "border": "#CC0000"},
    "HUL": {"bg": "#F5971D", "text": "#000000", "border": "#000000"},
    "IPS": {"bg": "#003399", "text": "#ffffff", "border": "#D20000"},
    "LEE": {"bg": "#ffffff", "text": "#1D428A", "border": "#1D428A"},
    "LEI": {"bg": "#003090", "text": "#ffffff", "border": "#FDBE11"},
    "LIV": {"bg": "#C8102E", "text": "#ffffff", "border": "#00B2A9"},
    "MCI": {"bg": "#6CABDD", "text": "#001838", "border": "#ffffff"},
    "MUN": {"bg": "#DA291C", "text": "#ffffff", "border": "#ffffff"},
    "NEW": {"bg": "#241F20", "text": "#ffffff", "border": "#41B6E6"},
    "NFO": {"bg": "#DD0000", "text": "#ffffff", "border": "#ffffff"},
    "SOU": {"bg": "#D71920", "text": "#ffffff", "border": "#132257"},
    "SUN": {"bg": "#EB172B", "text": "#ffffff", "border": "#000000"},
    "TOT": {"bg": "#132257", "text": "#ffffff", "border": "#ffffff"},
    "WHU": {"bg": "#7A263A", "text": "#1BB1E7", "border": "#1BB1E7"},
    "WOL": {"bg": "#FDB913", "text": "#231F20", "border": "#231F20"}
}

GK_PALETTE = {
    "ARS": {"bg": "#facc15", "text": "#000000", "border": "#EF0107"},
    "AVL": {"bg": "#4ade80", "text": "#000000", "border": "#670E36"},
    "BHA": {"bg": "#f97316", "text": "#000000", "border": "#ffffff"},
    "BOU": {"bg": "#facc15", "text": "#000000", "border": "#000000"},
    "BRE": {"bg": "#4ade80", "text": "#000000", "border": "#000000"},
    "CHE": {"bg": "#fb923c", "text": "#000000", "border": "#ffffff"},
    "COV": {"bg": "#9333ea", "text": "#ffffff", "border": "#59CBE8"},
    "CRY": {"bg": "#fde047", "text": "#000000", "border": "#1B458F"},
    "EVE": {"bg": "#4ade80", "text": "#000000", "border": "#003399"},
    "FUL": {"bg": "#facc15", "text": "#000000", "border": "#000000"},
    "HUL": {"bg": "#9333ea", "text": "#ffffff", "border": "#F5971D"},
    "IPS": {"bg": "#ec4899", "text": "#ffffff", "border": "#ffffff"},
    "LEE": {"bg": "#facc15", "text": "#1D428A", "border": "#1D428A"},
    "LEI": {"bg": "#fb923c", "text": "#000000", "border": "#ffffff"},
    "LIV": {"bg": "#4ade80", "text": "#000000", "border": "#ffffff"},
    "MCI": {"bg": "#f97316", "text": "#000000", "border": "#6CABDD"},
    "MUN": {"bg": "#22c55e", "text": "#000000", "border": "#ffffff"},
    "NEW": {"bg": "#a3e635", "text": "#000000", "border": "#ffffff"},
    "NFO": {"bg": "#facc15", "text": "#000000", "border": "#DD0000"},
    "SOU": {"bg": "#fde047", "text": "#000000", "border": "#132257"},
    "SUN": {"bg": "#4ade80", "text": "#000000", "border": "#000000"},
    "TOT": {"bg": "#facc15", "text": "#132257", "border": "#132257"},
    "WHU": {"bg": "#4ade80", "text": "#000000", "border": "#7A263A"},
    "WOL": {"bg": "#9333ea", "text": "#ffffff", "border": "#FDB913"}
}

POS_ORDER = {"GKP": 1, "DEF": 2, "MID": 3, "FWD": 4}

PULSE_HEADERS = {
    "Origin": "https://www.premierleague.com",
    "Referer": "https://www.premierleague.com/",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
    "account": "premierleague"
}

CLUB_SEARCH_KEYWORDS = {
    "ARS": "arsenal", "AVL": "aston villa", "BHA": "brighton", "BOU": "bournemouth",
    "BRE": "brentford", "CHE": "chelsea", "COV": "coventry", "CRY": "crystal palace",
    "EVE": "everton", "FUL": "fulham", "HUL": "hull", "IPS": "ipswich",
    "LEE": "leeds", "LEI": "leicester", "LIV": "liverpool", "MCI": "manchester city",
    "MUN": "manchester united", "NEW": "newcastle", "NFO": "nottingham",
    "SOU": "southampton", "SUN": "sunderland", "TOT": "tottenham",
    "WHU": "west ham", "WOL": "wolverhampton"
}

VAPID_PRIVATE_KEY = "SPXvvzkxVdsxWXj-8RfQXdBCxrcQdrgO3NNZXGvNP7Q"
VAPID_CLAIMS = {"sub": "mailto:commissar@cdp.com"}

# ==========================================
# CACHED API WRAPPERS
# ==========================================
@ttl_cache(300)
def cached_fpl_static():
    return engine.fetch_fpl_static()

@ttl_cache(45)
def cached_league_data(league_id: int):
    return engine.fetch_league_data(league_id)

@ttl_cache(30)
def cached_all_fixtures():
    return engine.fetch_all_epl_fixtures()

def _is_gw_completed(gw: int) -> bool:
    all_f = _MEMORY_CACHE.get(("cached_all_fixtures", (), ()))
    fixes = all_f[0] if all_f else None
    if not fixes:
        return False
    gw_f = [f for f in fixes if int(f.get("event") or 0) == int(gw or 0)]
    return bool(gw_f) and all(f.get("finished", False) for f in gw_f)

def _is_gw_started_or_completed(gw: int) -> bool:
    all_f = _MEMORY_CACHE.get(("cached_all_fixtures", (), ()))
    fixes = all_f[0] if all_f else None
    if not fixes:
        return False
    gw_f = [f for f in fixes if int(f.get("event") or 0) == int(gw or 0)]
    return bool(gw_f) and any(f.get("started", False) or f.get("finished", False) for f in gw_f)

def cached_live_event(gw: int):
    gw_int = int(gw or 0)
    key = ("cached_live_event", (gw_int,), ())
    now = time.time()
    ttl = 86400 if _is_gw_completed(gw_int) else 20
    stale_val = None
    if key in _MEMORY_CACHE:
        val, ts = _MEMORY_CACHE[key]
        if now - ts < ttl:
            return val
        stale_val = val
    res = engine.fetch_live_event(gw_int)
    if not res:
        return stale_val if stale_val is not None else res
    _MEMORY_CACHE[key] = (res, now)
    return res

def cached_entry_event(entry_id: int, gw: int):
    eid_int = int(entry_id or 0)
    gw_int = int(gw or 0)
    key = ("cached_entry_event", (eid_int, gw_int), ())
    now = time.time()
    ttl = 86400 if _is_gw_started_or_completed(gw_int) else 120
    stale_val = None
    if key in _MEMORY_CACHE:
        val, ts = _MEMORY_CACHE[key]
        if now - ts < ttl:
            return val
        stale_val = val
    res = engine.fetch_entry_event(eid_int, gw_int)
    if not res:
        return stale_val if stale_val is not None else res
    _MEMORY_CACHE[key] = (res, now)
    return res

@ttl_cache(25)
def cached_epl_fixtures(gw: int):
    try:
        r = requests.get(f"https://fantasy.premierleague.com/api/fixtures/?event={gw}", timeout=4)
        if r.status_code == 200:
            return r.json()
    except Exception:
        pass
    all_f = cached_all_fixtures() or []
    return [f for f in all_f if f.get("event") == gw]

# ==========================================
# CORE HELPERS & LINEUP ENGINE
# ==========================================
def safe_int(val):
    try:
        if val is None or val == "":
            return 0
        return int(float(val))
    except Exception:
        return 0

def get_availability_multiplier(raw_elem):
    status = str(raw_elem.get("status", "a")).lower()
    chance = raw_elem.get("chance_of_playing_next_round")
    if status in ["i", "s", "u"]:
        return 0.0
    if chance is not None and not pd.isna(chance):
        try:
            val = float(chance)
            if val >= 75: return 0.9
            if val >= 50: return 0.6
            if val >= 25: return 0.3
            return 0.0
        except Exception:
            pass
    return 0.6 if status == "d" else 1.0

def get_health_label(raw_elem):
    status = str(raw_elem.get("status", "a")).lower()
    chance = raw_elem.get("chance_of_playing_next_round")
    if status == "i": return "Injured (0%)"
    if status == "s": return "Suspended (0%)"
    if status == "u": return "Unavailable (0%)"
    if status == "d":
        if chance is not None and not pd.isna(chance):
            return f"Doubtful ({safe_int(chance)}%)"
        return "Doubtful (50%)"
    return "Fit (100%)"

def get_fdr_multiplier(team_id, current_gw, all_fixtures_list):
    if not all_fixtures_list or not team_id:
        return 1.0
    gw_fixes = [f for f in all_fixtures_list if f.get("event") == current_gw]
    if not gw_fixes:
        return 1.0
    team_fixes = [f for f in gw_fixes if f.get("team_h") == team_id or f.get("team_a") == team_id]
    if not team_fixes:
        return 0.0
    total = 0.0
    for fix in team_fixes:
        diff = fix.get("team_h_difficulty", 3) if fix.get("team_h") == team_id else fix.get("team_a_difficulty", 3)
        total += 1.10 if diff <= 2 else (1.00 if diff == 3 else (0.92 if diff == 4 else 0.85))
    return total

def extract_defcon_flag(elem_stats, elem_explain, pos_type):
    if not isinstance(elem_stats, dict):
        return False
    cbi = safe_int(elem_stats.get("clearances_blocks_interceptions", 0) or elem_stats.get("cbi", 0))
    tackles = safe_int(elem_stats.get("tackles", 0))
    recoveries = safe_int(elem_stats.get("recoveries", 0) or elem_stats.get("ball_recoveries", 0))
    dc_direct = safe_int(elem_stats.get("defensive_contributions", 0) or elem_stats.get("defcon", 0) or elem_stats.get("cbit", 0))

    calc_val = dc_direct if dc_direct > 0 else (cbi + tackles + recoveries if pos_type in [3, 4] else cbi + tackles)
    is_hit = False
    explain_val = 0
    stat_items = []

    if isinstance(elem_explain, list):
        for item in elem_explain:
            if isinstance(item, dict):
                if "stats" in item and isinstance(item["stats"], list):
                    stat_items.extend(item["stats"])
                else:
                    stat_items.append(item)
            elif isinstance(item, list):
                for sub in item:
                    if isinstance(sub, dict):
                        stat_items.append(sub)

    for s_item in stat_items:
        if isinstance(s_item, dict):
            ident = str(s_item.get("identifier", "")).lower()
            pts = safe_int(s_item.get("points", 0))
            val = safe_int(s_item.get("value", 0))
            if ident in ["defensive_contributions", "defcon", "cbit", "cbi"] and (pts >= 2 or val >= 10):
                is_hit = True
                explain_val = max(explain_val, val)

    final_val = max(calc_val, explain_val)
    threshold = 10 if pos_type == 2 else 12
    return (pos_type in [2, 3, 4] and final_val >= threshold) or is_hit

def full_evaluate_lineup(picks_list, live_elements, element_lookup, club_minutes, pos_map, team_map, current_gw=1, all_fixtures_list=None):
    if not picks_list or not picks_list.get("picks"):
        return [], [], 0, 0.0, 0, 0, 0, 0

    raw_players = []
    for p in picks_list.get("picks", []):
        elem_id = p["element"]
        raw_elem = element_lookup.get(elem_id, {})
        e_data = live_elements.get(str(elem_id)) or live_elements.get(elem_id) or {}
        stats = e_data.get("stats", {}) if isinstance(e_data, dict) else {}
        explain_raw = e_data.get("explain", []) if isinstance(e_data, dict) else []

        pos_type = raw_elem.get("element_type", 1)
        pos_str = pos_map.get(pos_type, "MID")
        club_id = raw_elem.get("team")

        opp_str = "-"
        if all_fixtures_list and club_id:
            team_fixes = [
                f for f in all_fixtures_list
                if f.get("event") == current_gw and (f.get("team_h") == club_id or f.get("team_a") == club_id)
            ]
            if team_fixes:
                opp_labels = []
                for tf in team_fixes:
                    if tf.get("team_h") == club_id:
                        opp_labels.append(f"{team_map.get(tf.get('team_a'), 'OPP')} (H)")
                    else:
                        opp_labels.append(f"{team_map.get(tf.get('team_h'), 'OPP')} (A)")
                opp_str = ", ".join(opp_labels)
            else:
                opp_str = "Blank"

        mins = safe_int(stats.get("minutes", 0))
        pts = safe_int(stats.get("total_points", 0))
        team_mins = club_minutes.get(club_id, 0)

        avail = get_availability_multiplier(raw_elem)
        form_val = float(raw_elem.get("form") or 0.0)
        ppg_val = float(raw_elem.get("points_per_game") or 2.0)
        base_exp = ((ppg_val * 0.6) + (form_val * 0.4)) * avail

        season_mins = float(raw_elem.get("minutes") or 0.0)
        if current_gw > 3 and (season_mins / max(1.0, float(current_gw * 60))) < 0.6:
            base_exp *= 0.8
        if base_exp <= 0 and avail > 0:
            base_exp = 2.0
        base_exp *= get_fdr_multiplier(club_id, current_gw, all_fixtures_list)

        club_is_ft = False
        club_is_live = False
        match_minute = 45
        if all_fixtures_list and club_id:
            c_fixes = [
                fix for fix in all_fixtures_list
                if fix.get("event") == current_gw and (fix.get("team_h") == club_id or fix.get("team_a") == club_id)
            ]
            if c_fixes:
                if all(fix.get("finished", False) or fix.get("finished_provisional", False) for fix in c_fixes):
                    club_is_ft = True
                elif any(fix.get("started", False) for fix in c_fixes):
                    club_is_live = True
                    for fix in c_fixes:
                        if fix.get("started", False) and not (fix.get("finished", False) or fix.get("finished_provisional", False)):
                            match_minute = safe_int(fix.get("minutes", 45))
                            break
        else:
            club_is_ft = (team_mins >= 985)
            club_is_live = (team_mins > 0 and not club_is_ft)

        if club_is_ft:
            state = "FT" if mins > 0 else "DNP"
            proj = float(pts) if mins > 0 else 0.0
        elif club_is_live or team_mins > 0:
            state = "LIVE"
            rem_frac = max(0.0, (90.0 - float(match_minute)) / 90.0)
            if mins > 0:
                proj = round(float(pts) + (1.0 if match_minute < 60 else 0.0) + (max(0.0, base_exp - 2.0) * rem_frac), 1)
            else:
                proj = round(base_exp * 0.25 * rem_frac, 1)
        else:
            state = "YTP"
            proj = round(base_exp, 1)

        raw_players.append({
            "id": elem_id,
            "Player": str(raw_elem.get("web_name", "Unknown")),
            "pos_num": pos_type,
            "Pos": pos_str,
            "Club": str(team_map.get(club_id, "PL")).upper(),
            "Opp": opp_str,
            "club_id": club_id,
            "status": str(raw_elem.get("status", "a")).lower(),
            "chance_of_playing_next_round": raw_elem.get("chance_of_playing_next_round"),
            "State": state,
            "Mins": mins,
            "Pts": pts,
            "Proj": proj,
            "G": safe_int(stats.get("goals_scored", 0)),
            "A": safe_int(stats.get("assists", 0)),
            "CS": safe_int(stats.get("clean_sheets", 0)),
            "GC": safe_int(stats.get("goals_conceded", 0)),
            "Bonus": safe_int(stats.get("bonus", 0)),
            "YC": safe_int(stats.get("yellow_cards", 0)),
            "RC": safe_int(stats.get("red_cards", 0)),
            "Saves": safe_int(stats.get("saves", 0)),
            "Penalties_Saved": safe_int(stats.get("penalties_saved", 0)),
            "Penalties_Missed": safe_int(stats.get("penalties_missed", 0)),
            "DEFCON_Achieved": extract_defcon_flag(stats, explain_raw, pos_type),
            "pick_pos": safe_int(p.get("position", 99)),
            "is_starter": safe_int(p.get("position", 99)) <= 11,
            "sub_action": ""
        })

    starters = [r for r in raw_players if r["is_starter"]]
    bench = sorted([r for r in raw_players if not r["is_starter"]], key=lambda x: x["pick_pos"])

    used_bench_ids = set()
    gk_starter = next((s for s in starters if s["Pos"] == "GKP"), None)
    if gk_starter and gk_starter["State"] == "DNP":
        gk_bench = next((b for b in bench if b["Pos"] == "GKP" and b["State"] != "DNP"), None)
        if gk_bench:
            gk_starter["sub_action"] = "Subbed Off"
            gk_starter["bench_slot"] = gk_bench["pick_pos"]
            gk_bench["sub_action"] = "Subbed On"
            used_bench_ids.add(gk_bench["id"])

    for dnp_s in [s for s in starters if s["Pos"] != "GKP" and s["State"] == "DNP"]:
        for b_cand in bench:
            if b_cand["Pos"] == "GKP" or b_cand["id"] in used_bench_ids or b_cand["State"] == "DNP":
                continue
            cur_form = [s["Pos"] for s in starters if s["sub_action"] != "Subbed Off" and s["id"] != dnp_s["id"]] + [b_cand["Pos"]]
            if cur_form.count("DEF") >= 3 and cur_form.count("MID") >= 2 and cur_form.count("FWD") >= 1:
                dnp_s["sub_action"] = "Subbed Off"
                dnp_s["bench_slot"] = b_cand["pick_pos"]
                b_cand["sub_action"] = "Subbed On"
                used_bench_ids.add(b_cand["id"])
                break

    active_lineup = [s for s in starters if s["sub_action"] != "Subbed Off"] + [b for b in bench if b["sub_action"] == "Subbed On"]
    live_score = sum(p["Pts"] for p in active_lineup)
    proj_score = round(sum(p["Proj"] for p in active_lineup), 1)
    in_play = sum(1 for p in active_lineup if p["State"] == "LIVE")
    yet_to_play = sum(1 for p in active_lineup if p["State"] == "YTP")
    bench_left_pts = sum(b["Pts"] for b in bench if b["sub_action"] != "Subbed On")

    gk_pts = sorted([p["Pts"] for p in raw_players if p["Pos"] == "GKP"], reverse=True)
    def_pts = sorted([p["Pts"] for p in raw_players if p["Pos"] == "DEF"], reverse=True)
    mid_pts = sorted([p["Pts"] for p in raw_players if p["Pos"] == "MID"], reverse=True)
    fwd_pts = sorted([p["Pts"] for p in raw_players if p["Pos"] == "FWD"], reverse=True)

    best_gk = gk_pts[0] if gk_pts else 0
    opt_score = live_score
    for d in range(3, len(def_pts) + 1):
        for m in range(2, len(mid_pts) + 1):
            f = 10 - d - m
            if 1 <= f <= len(fwd_pts):
                cand = best_gk + sum(def_pts[:d]) + sum(mid_pts[:m]) + sum(fwd_pts[:f])
                if cand > opt_score:
                    opt_score = cand

    starters_sorted = sorted(starters, key=lambda x: (x["pos_num"], -x["Pts"]))
    return starters_sorted, bench, live_score, proj_score, in_play, yet_to_play, bench_left_pts, opt_score

def build_badges(r):
    badges = []
    g = safe_int(r.get("G", 0))
    a = safe_int(r.get("A", 0))
    cs = safe_int(r.get("CS", 0))
    bonus = safe_int(r.get("Bonus", 0))
    p_saved = safe_int(r.get("Penalties_Saved", 0))
    p_missed = safe_int(r.get("Penalties_Missed", 0))
    pos = str(r.get("Pos", ""))

    if g > 0: badges.append(f"{g}⚽" if g > 1 else "⚽")
    if a > 0: badges.append(f"{a}🎯" if a > 1 else "🎯")
    if cs > 0 and pos in ["GKP", "DEF", "MID"]: badges.append("🛡️")
    if bool(r.get("DEFCON_Achieved", False)): badges.append("🔰")
    if bonus > 0: badges.append(f"{bonus}⭐")
    if p_saved > 0: badges.append(f"{p_saved}🧤" if p_saved > 1 else "🧤")
    if p_missed > 0: badges.append(f"{p_missed}❌" if p_missed > 1 else "❌")
    return " ".join(badges)

def split_squad_records(s_recs, b_recs):
    active, inactive = [], []
    for r in s_recs:
        (inactive if str(r.get("sub_action", "")).strip() == "Subbed Off" else active).append(r)
    for r in b_recs:
        (active if str(r.get("sub_action", "")).strip() == "Subbed On" else inactive).append(r)
    inactive = sorted(inactive, key=lambda x: (0 if str(x.get("Pos", "")) == "GKP" else 1, safe_int(x.get("bench_slot", x.get("pick_pos", 99)))))
    return active, inactive

def build_injury_forecast(raw_elem):
    status = str(raw_elem.get("status", "a")).lower()
    chance = raw_elem.get("chance_of_playing_next_round")
    news = str(raw_elem.get("news") or "").strip()
    health_lbl = get_health_label(raw_elem)

    if status == "a" and not news:
        return "✅ Fit & Available • Expected in squad for upcoming GW"

    c_val = safe_int(chance) if (chance is not None and not pd.isna(chance)) else (0 if status in ["i", "s", "u"] else 50)
    has_date_in_news = any(k in news.lower() for k in ["expected back", "until", "return"]) and "unknown" not in news.lower()

    if has_date_in_news:
        return f"🏥 {health_lbl} • {news}"
    if status == "s":
        return f"🟥 {health_lbl} • {news or 'Suspended'} (Est. Return: 1 to 3 match ban)"
    if status == "i" or c_val == 0:
        base_n = news if news else "Ruled out"
        return f"🚑 {health_lbl} • {base_n} (Est. Return: Out at least 2+ weeks)"
    if c_val == 25:
        return f"🟠 {health_lbl} • {news or 'Major doubt'} (Est. Return: Out 1 to 2 weeks)"
    if c_val == 50:
        return f"🟡 {health_lbl} • {news or '50/50 doubt'} (Est. Return: Late fitness test / 1 week)"
    if c_val == 75:
        return f"🟡 {health_lbl} • {news or 'Minor knock'} (Est. Return: Likely fit this GW)"
    return f"🏥 {health_lbl}" + (f" • {news}" if news else "")

def _get_last_5_gw_lookup(fin_events):
    last_5_gws = sorted(list(fin_events))[-5:] if fin_events else []
    if not last_5_gws:
        return [], {}
    cache_key = ("_get_last_5_gw_lookup", tuple(last_5_gws), ())
    now = time.time()
    if cache_key in _MEMORY_CACHE:
        val, ts = _MEMORY_CACHE[cache_key]
        if now - ts < 300:
            return last_5_gws, val

    def _load_ev(g_num):
        ld = cached_live_event(g_num) or {}
        return g_num, (ld.get("elements", {}) if isinstance(ld, dict) else {})

    with ThreadPoolExecutor(max_workers=5) as ex:
        ev_pairs = list(ex.map(_load_ev, last_5_gws))
    lookup = dict(ev_pairs)
    _MEMORY_CACHE[cache_key] = (lookup, now)
    return last_5_gws, lookup

def _format_last_5_pts(eid: int, last_5_gws: list, last_5_lookup: dict) -> str:
    if not last_5_gws:
        return "No completed GWs yet"
    s_id = str(eid)
    parts = []
    tot = 0
    for g_num in last_5_gws:
        el_map = last_5_lookup.get(g_num, {})
        e_obj = el_map.get(s_id) or el_map.get(eid) or {}
        pts = safe_int((e_obj.get("stats", {}) if isinstance(e_obj, dict) else {}).get("total_points", 0))
        tot += pts
        parts.append(f"GW{g_num}: {pts}")
    return " • ".join(parts) + f" ({tot} pts)"

def make_pitch_payload(active, inactive, show_proj_pill=False):
    rows = [[], [], [], []]
    subs = []

    def format_player_token(r, is_bench=False):
        club = str(r.get("Club", "PL")).strip().upper()
        pos_str = str(r.get("Pos", "")).strip().upper()
        if pos_str == "GKP":
            pal = GK_PALETTE.get(club, {"bg": "#facc15", "text": "#000000", "border": "#ffffff"})
        else:
            pal = CLUB_PALETTE.get(club, {"bg": "#1e293b", "text": "#ffffff", "border": "#ffffff"})
        raw_status = str(r.get("status", "a")).lower()
        chance_val = r.get("chance_of_playing_next_round")
        flag = ""
        if raw_status == "s":
            flag = "s"
        elif raw_status in ["i", "u"]:
            flag = "red"
        elif raw_status == "d":
            c_num = safe_int(chance_val) if chance_val is not None and not pd.isna(chance_val) else 50
            flag = "orange" if c_num <= 25 else "yellow"

        pts_val = safe_int(r.get("Pts", 0))
        proj_val = float(r.get("Proj", 0.0))
        state_str = str(r.get("State", "FT")).upper()
        pill_text = f"{proj_val:.1f} pts" if show_proj_pill else ("⏳ YTP" if state_str == "YTP" else f"{pts_val} pts")
        is_season_card = bool(r.get("is_season_card", False))

        return {
            "name": str(r.get("Player", "Unknown")),
            "pos": str(r.get("Pos", "")),
            "club": club,
            "bg": pal["bg"],
            "text": pal["text"],
            "border": pal["border"],
            "fixture": str(r.get("Opp", "")),
            "pts": pts_val,
            "proj": f"{proj_val:.1f}",
            "pill_text": pill_text,
            "mins": safe_int(r.get("Mins", 0)),
            "g": safe_int(r.get("G", 0)),
            "a": safe_int(r.get("A", 0)),
            "cs": safe_int(r.get("CS", 0)),
            "gc": safe_int(r.get("GC", 0)),
            "bonus": safe_int(r.get("Bonus", 0)),
            "saves": safe_int(r.get("Saves", 0)),
            "yc": safe_int(r.get("YC", 0)),
            "rc": safe_int(r.get("RC", 0)),
            "p_saved": safe_int(r.get("Penalties_Saved", 0)),
            "p_missed": safe_int(r.get("Penalties_Missed", 0)),
            "defcon_hit": bool(r.get("DEFCON_Achieved", False)),
            "state": state_str,
            "sub_action": str(r.get("sub_action", "")).strip(),
            "is_bench": is_bench,
            "flag": flag,
            "events": "" if is_season_card else build_badges(r),
            "is_season_card": is_season_card,
            "full_name": str(r.get("full_name", r.get("Player", "Unknown"))),
            "club_full": str(r.get("club_full", club)),
            "injury_forecast": str(r.get("injury_forecast", "")),
            "last_5_str": str(r.get("last_5_str", "")),
            "next_3": str(r.get("next_3", "")),
            "owner": str(r.get("owner_label", "")),
            "form": str(r.get("form", "0.0")),
            "ppg": str(r.get("ppg", "0.0"))
        }

    for r in active:
        p_dict = format_player_token(r, is_bench=False)
        if p_dict["pos"] == "GKP": rows[0].append(p_dict)
        elif p_dict["pos"] == "DEF": rows[1].append(p_dict)
        elif p_dict["pos"] == "MID": rows[2].append(p_dict)
        elif p_dict["pos"] == "FWD": rows[3].append(p_dict)

    for r in inactive:
        subs.append(format_player_token(r, is_bench=True))

    return {"pitch": [r for r in rows if r], "subs": subs}

def make_table_payload(s_recs, b_recs):
    def parse_row(r):
        pos = str(r.get("Pos", ""))
        return {
            "name": str(r.get("Player", "Unknown")),
            "pos": pos,
            "opp": str(r.get("Opp", "-")).replace(" (H)", " [H]").replace(" (A)", " [A]"),
            "mins": safe_int(r.get("Mins", 0)),
            "g": safe_int(r.get("G", 0)),
            "a": safe_int(r.get("A", 0)),
            "cs": safe_int(r.get("CS", 0)) if pos in ["GKP", "DEF", "MID"] else "•",
            "bonus": safe_int(r.get("Bonus", 0)),
            "pts": safe_int(r.get("Pts", 0))
        }

    b_sorted = sorted(b_recs, key=lambda x: (0 if str(x.get("Pos", "")) == "GKP" else 1, safe_int(x.get("pick_pos", 99))))
    return {
        "starters": [parse_row(r) for r in s_recs],
        "subs": [parse_row(r) for r in b_sorted]
    }

def make_progression_payload(a1, a2, t1_act, t2_act, gw_fixtures, team_map):
    def is_fix_played(f):
        if f.get("started", False) or f.get("finished", False) or f.get("finished_provisional", False):
            return True
        h_id = safe_int(f.get("team_h"))
        a_id = safe_int(f.get("team_a"))
        for p in (t1_act + t2_act):
            if safe_int(p.get("club_id")) in (h_id, a_id):
                if str(p.get("State", "")).upper() in ("LIVE", "FT") or safe_int(p.get("Mins", 0)) > 0:
                    return True
        return False

    def get_fixture_contributors(active_players, h_id, a_id):
        entries_list = []
        for p in active_players:
            if safe_int(p.get("club_id")) in (safe_int(h_id), safe_int(a_id)):
                p_name = str(p.get("Player", "Unknown"))
                cats = []
                g = safe_int(p.get("G", 0))
                a = safe_int(p.get("A", 0))
                cs = safe_int(p.get("CS", 0))
                bonus = safe_int(p.get("Bonus", 0))
                pos = str(p.get("Pos", ""))

                if g > 0: cats.append(f"{g}⚽" if g > 1 else "⚽")
                if a > 0: cats.append(f"{a}🎯" if a > 1 else "🎯")
                if cs > 0 and pos in ["GKP", "DEF"]: cats.append("🛡️")
                if bool(p.get("DEFCON_Achieved", False)): cats.append("🔰")
                if bonus > 0: cats.append(f"{bonus}⭐")

                if cats:
                    entries_list.append(f"{p_name} ({' '.join(cats)})")
        return ", ".join(entries_list) if entries_list else "None"

    def get_proj_contributors(active_players, h_id, a_id, unplayed_counts):
        entries_list = []
        for p in active_players:
            cid = safe_int(p.get("club_id"))
            if cid in (safe_int(h_id), safe_int(a_id)):
                p_name = str(p.get("Player", "Unknown"))
                p_proj = float(p.get("Proj", 0.0)) / max(1, unplayed_counts.get(cid, 1))
                entries_list.append(f"{p_name} ({p_proj:.1f} proj)")
        return ", ".join(entries_list) if entries_list else "None"

    ordered_fixtures = sorted(
        gw_fixtures or [],
        key=lambda x: (0 if is_fix_played(x) else 1, str(x.get("kickoff_time") or ""), safe_int(x.get("id")))
    )

    unplayed_counts = {}
    for f in ordered_fixtures:
        if not is_fix_played(f):
            h_id = safe_int(f.get("team_h"))
            a_id = safe_int(f.get("team_a"))
            unplayed_counts[h_id] = unplayed_counts.get(h_id, 0) + 1
            unplayed_counts[a_id] = unplayed_counts.get(a_id, 0) + 1

    fixtures_list = []
    c1, c2 = 0.0, 0.0

    for f in ordered_fixtures:
        h_id = f.get("team_h")
        a_id = f.get("team_a")
        m_label = f"{team_map.get(h_id, 'H')} v {team_map.get(a_id, 'A')}"
        played = is_fix_played(f)

        if played:
            fp1 = sum(safe_int(p.get("Pts", 0)) for p in t1_act if safe_int(p.get("club_id")) in (safe_int(h_id), safe_int(a_id)))
            fp2 = sum(safe_int(p.get("Pts", 0)) for p in t2_act if safe_int(p.get("club_id")) in (safe_int(h_id), safe_int(a_id)))
            c1 += fp1
            c2 += fp2
            ev1 = get_fixture_contributors(t1_act, h_id, a_id)
            ev2 = get_fixture_contributors(t2_act, h_id, a_id)
            fixtures_list.append({
                "match": m_label,
                "is_proj": False,
                "m1": {"manager": str(a1), "pts": int(round(c1)), "added": f"+{fp1}", "events": ev1, "color": "#f59e0b"},
                "m2": {"manager": str(a2), "pts": int(round(c2)), "added": f"+{fp2}", "events": ev2, "color": "#38bdf8"}
            })
        else:
            fp1 = sum(float(p.get("Proj", 0.0)) / max(1, unplayed_counts.get(safe_int(p.get("club_id")), 1)) for p in t1_act if safe_int(p.get("club_id")) in (safe_int(h_id), safe_int(a_id)))
            fp2 = sum(float(p.get("Proj", 0.0)) / max(1, unplayed_counts.get(safe_int(p.get("club_id")), 1)) for p in t2_act if safe_int(p.get("club_id")) in (safe_int(h_id), safe_int(a_id)))
            c1 = round(c1 + fp1, 1)
            c2 = round(c2 + fp2, 1)
            ev1 = get_proj_contributors(t1_act, h_id, a_id, unplayed_counts)
            ev2 = get_proj_contributors(t2_act, h_id, a_id, unplayed_counts)
            fixtures_list.append({
                "match": m_label,
                "is_proj": True,
                "m1": {"manager": str(a1), "pts": round(c1, 1), "added": f"+{fp1:.1f} proj", "events": ev1, "color": "#94a3b8"},
                "m2": {"manager": str(a2), "pts": round(c2, 1), "added": f"+{fp2:.1f} proj", "events": ev2, "color": "#94a3b8"}
            })

    return {"fixtures": fixtures_list}

def detect_current_gw(league_details):
    matches = league_details.get("matches", []) if league_details else []
    if matches:
        all_gws = sorted(list({m["event"] for m in matches}))
        unplayed = sorted(list({m["event"] for m in matches if not m.get("finished", False)}))
        detected_gw = unplayed[0] if unplayed else (all_gws[-1] if all_gws else 1)
        return detected_gw, all_gws

    # Fallback if league_details is temporarily locked during FPL waiver/lineup processing
    static_data = cached_fpl_static() or {}
    events_obj = static_data.get("events", {})
    if isinstance(events_obj, dict) and events_obj.get("current"):
        return int(events_obj["current"]), list(range(1, 39))
    return 1, list(range(1, 39))

# ==========================================
# STATIC & AUTH ROUTES
# ==========================================
@app.get("/api/login")
def verify_login(alias: str, pin: str):
    if MANAGER_PINS.get(alias) == str(pin):
        default_league = MANAGER_LEAGUES.get(alias, 63)
        return {"status": "success", "default_league": default_league}
    return {"status": "error", "message": "Incorrect PIN. The Commissar is watching."}

@app.get("/")
def serve_index():
    return FileResponse(
        base_dir / "index.html",
        headers={"Cache-Control": "no-store, no-cache, must-revalidate, max-age=0"}
    )

@app.get("/sw.js")
def serve_sw():
    return FileResponse(
        base_dir / "sw.js",
        media_type="application/javascript",
        headers={"Cache-Control": "no-store, no-cache, must-revalidate, max-age=0"}
    )

@app.get("/manifest.json")
def serve_manifest():
    return FileResponse(base_dir / "manifest.json", media_type="application/manifest+json")

@app.get("/icon.png")
def serve_icon():
    return FileResponse(base_dir / "icon.png", media_type="image/png")

@app.get("/badge.png")
def serve_badge():
    for p in [base_dir / "badge.png", assets_folder / "badge.png"]:
        if p.exists() and p.is_file():
            return FileResponse(p, media_type="image/png")
    return FileResponse(base_dir / "icon.png", media_type="image/png")

@app.get("/api/logo")
def serve_primary_logo():
    candidates = [
        base_dir / "icon.png",
        base_dir / "logo.png",
        base_dir / "logo.jpg",
        assets_folder / "icon.png",
        assets_folder / "logo.png",
        assets_folder / "logo.jpg",
        base_dir / "Splash_Logo_1.png",
        assets_folder / "Splash_Logo_1.png"
    ]
    for p in candidates:
        if p.exists() and p.is_file():
            return FileResponse(p)
    return Response(status_code=404)

@app.get("/api/logo_secondary")
def serve_secondary_logo():
    candidates = [
        base_dir / "Splash_Logo_2.png",
        base_dir / "Splash_Logo_2.jpg",
        base_dir / "Splash_Logo_2.jpeg",
        base_dir / "Splash_Logo2.png",
        base_dir / "Splash_Logo2.jpg",
        assets_folder / "Splash_Logo_2.png",
        assets_folder / "Splash_Logo_2.jpg",
        assets_folder / "Splash_Logo_2.jpeg",
        assets_folder / "Splash_Logo2.png",
        assets_folder / "Splash_Logo2.jpg"
    ]
    for p in candidates:
        if p.exists() and p.is_file():
            return FileResponse(p)
    for folder in [base_dir, assets_folder]:
        if folder.exists() and folder.is_dir():
            for f in folder.iterdir():
                if f.is_file() and f.stem.lower().replace("_", "") == "splashlogo2":
                    return FileResponse(f)
    return Response(status_code=404)

@app.get("/api/league_data")
def get_league_data():
    teams = engine.get_all_32_teams_registry()
    return {"status": "success", "manager_count": len(teams) if teams else 0, "data": teams}

@app.get("/api/ping")
def ping(background_tasks: BackgroundTasks):
    background_tasks.add_task(run_automated_push_checks)
    return {"status": "alive"}

# ==========================================
# 1. HOME SUMMARY (TIMERS & CBWCBW TRACKER)
# ==========================================
@ttl_cache(60)
@ttl_cache(90)
def compute_cbwcbw_tracker(gw_num: int):
    static_data = cached_fpl_static()
    all_fixtures = cached_all_fixtures() or []
    if not static_data:
        return 32, []

    gw_fixtures = [f for f in all_fixtures if f.get("event") == gw_num]
    if not gw_fixtures or not any(f.get("started", False) for f in gw_fixtures):
        return 32, []

    live_data = cached_live_event(gw_num)
    pos_map = {item["id"]: item["singular_name_short"] for item in static_data.get("element_types", [])}
    team_map = {item["id"]: item["short_name"] for item in static_data.get("teams", [])}
    element_lookup = {item["id"]: item for item in static_data.get("elements", [])}
    live_elements = live_data.get("elements", {}) if live_data else {}

    club_minutes = {}
    for elem_str_id, e_info in live_elements.items():
        try:
            c_id = element_lookup.get(int(elem_str_id), {}).get("team")
            if c_id:
                club_minutes[c_id] = club_minutes.get(c_id, 0) + safe_int(e_info.get("stats", {}).get("minutes", 0))
        except Exception:
            pass

    unique_teams = []
    with ThreadPoolExecutor(max_workers=4) as l_ex:
        league_results = list(l_ex.map(lambda item: (item[0], cached_league_data(item[1])[0]), LEAGUE_PRESETS.items()))

    for l_key, ld in league_results:
        if ld:
            for e in ld.get("league_entries", []):
                alias = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
                if e.get("entry_id"):
                    unique_teams.append({
                        "alias": alias,
                        "entry_id": e.get("entry_id"),
                        "div": l_key.split(" ")[0]
                    })

    def eval_mgr(info):
        picks = cached_entry_event(info["entry_id"], gw_num)
        s_recs, b_recs, _, _, in_play, ytp, _, _ = full_evaluate_lineup(
            picks, live_elements, element_lookup, club_minutes, pos_map, team_map, gw_num, all_fixtures
        )
        active_xi, _ = split_squad_records(s_recs, b_recs)

        def check_player_pos_return(p):
            g = safe_int(p.get("G", 0))
            a = safe_int(p.get("A", 0))
            bonus = safe_int(p.get("Bonus", 0))
            saves = safe_int(p.get("Saves", 0))
            p_saved = safe_int(p.get("Penalties_Saved", 0))
            defcon = bool(p.get("DEFCON_Achieved", False))
            cs = safe_int(p.get("CS", 0))
            pos = str(p.get("Pos", "")).upper()
            return (
                g > 0 or a > 0 or bonus > 0 or p_saved > 0 or defcon
                or (cs > 0 and pos in ["GKP", "DEF", "MID"])
                or (saves >= 3 and pos == "GKP")
            )

        has_return = any(check_player_pos_return(p) for p in active_xi)
        if not has_return:
            rem_players = in_play + ytp
            is_locked = (rem_players == 0 and len(active_xi) > 0 and any(safe_int(p.get("Mins", 0)) > 0 for p in active_xi))
            return {
                "alias": info["alias"],
                "div": info["div"],
                "rem": rem_players,
                "is_locked": is_locked
            }
        return None

    with ThreadPoolExecutor(max_workers=10) as ex:
        res_list = list(ex.map(eval_mgr, unique_teams))

    at_risk = [r for r in res_list if r is not None]
    at_risk = sorted(at_risk, key=lambda x: (not x["is_locked"], x["rem"], x["alias"].lower()))
    return len(at_risk), at_risk

@app.get("/api/home_summary")
def get_home_summary(league_id: int = 63, alias: str = ""):
    clean_alias = str(alias).strip()
    if not clean_alias or clean_alias.lower() == "admin":
        clean_alias = "Andy"
    user_lid = MANAGER_LEAGUES.get(clean_alias, safe_int(league_id) or 63)
    user_div = LEAGUE_ID_TO_KEY.get(user_lid, "CDP").split(" ")[0]

    static_data = cached_fpl_static()
    league_details, _ = cached_league_data(user_lid)
    all_fixtures = cached_all_fixtures()

    # current_gw stays on the active round until FPL officially marks all league matches finished
    current_gw, _ = detect_current_gw(league_details)
    gw_fixes_now = [f for f in (all_fixtures or []) if safe_int(f.get("event")) == current_gw]
    gw_matches = [m for m in (league_details or {}).get("matches", []) if safe_int(m.get("event")) == current_gw]
    fpl_gw_locked = bool(gw_matches) and all(m.get("finished", False) for m in gw_matches)

    gw_is_live = (
        bool(gw_fixes_now)
        and any(f.get("started", False) or f.get("finished", False) for f in gw_fixes_now)
        and not fpl_gw_locked
    )

    events_list = static_data.get("events", []) if static_data else []
    if isinstance(events_list, dict):
        events_list = events_list.get("data", [])

    target_ev = next((ev for ev in events_list if safe_int(ev.get("id")) == current_gw), None)
    lineup_iso = target_ev.get("deadline_time") if target_ev else None

    if not lineup_iso and gw_fixes_now:
        ko_fixes = [f for f in gw_fixes_now if f.get("kickoff_time")]
        if ko_fixes:
            earliest_ko = sorted(ko_fixes, key=lambda x: x.get("kickoff_time"))[0].get("kickoff_time")
            try:
                lineup_dt = pd.to_datetime(earliest_ko) - pd.Timedelta(minutes=90)
                lineup_iso = lineup_dt.strftime("%Y-%m-%dT%H:%M:%SZ")
            except Exception:
                pass

    waiver_dt_utc = None
    if lineup_iso:
        try:
            lineup_dt = pd.to_datetime(lineup_iso, utc=True)
            waiver_dt_utc = lineup_dt - pd.Timedelta(hours=24)
            waiver_iso = waiver_dt_utc.strftime("%Y-%m-%dT%H:%M:%SZ")
        except Exception:
            waiver_iso = lineup_iso
    else:
        lineup_iso = ""
        waiver_iso = ""

    entries = (league_details or {}).get("league_entries", [])
    lentry_map = {e.get("id"): e for e in entries}
    my_lentry_id = None
    for e in entries:
        m_a = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
        if m_a.lower() == clean_alias.lower():
            my_lentry_id = e.get("id")
            clean_alias = m_a
            break

    cup_df = load_cup_matches_df()

    def build_gw_fixtures_for_manager(g_num, include_scores=False):
        lg_obj = None
        if my_lentry_id:
            for m in (league_details or {}).get("matches", []):
                if safe_int(m.get("event")) == g_num and (m.get("league_entry_1") == my_lentry_id or m.get("league_entry_2") == my_lentry_id):
                    is_m1 = (m.get("league_entry_1") == my_lentry_id)
                    opp_le_id = m.get("league_entry_2") if is_m1 else m.get("league_entry_1")
                    opp_entry = lentry_map.get(opp_le_id, {})
                    opp_alias = engine.get_manager_alias(opp_entry.get("player_first_name", ""), opp_entry.get("player_last_name", ""))
                    my_s, opp_s = None, None
                    if include_scores:
                        if m.get("finished", False):
                            my_s = safe_int(m.get("league_entry_1_points") if is_m1 else m.get("league_entry_2_points"))
                            opp_s = safe_int(m.get("league_entry_2_points") if is_m1 else m.get("league_entry_1_points"))
                        else:
                            my_eval = evaluate_cup_manager_gw(clean_alias, g_num)
                            opp_eval = evaluate_cup_manager_gw(opp_alias, g_num)
                            my_s = my_eval.get("score", 0)
                            opp_s = opp_eval.get("score", 0)
                    lg_obj = {
                        "gw": g_num,
                        "div": user_div,
                        "league_id": user_lid,
                        "opponent": opp_alias,
                        "my_score": my_s,
                        "opp_score": opp_s
                    }
                    break

        cp_obj = None
        if cup_df is not None and not cup_df.empty:
            gw_cup = cup_df[cup_df["Week"] == g_num]
            for _, r in gw_cup.iterrows():
                t1 = str(r.get("Team 1", "")).strip()
                t2 = str(r.get("Team 2", "")).strip()
                if t1.lower() == clean_alias.lower() or t2.lower() == clean_alias.lower():
                    c_opp = t2 if t1.lower() == clean_alias.lower() else t1
                    c_stage = f"{str(r.get('Stage', '')).strip()} {str(r.get('Leg', '')).strip()}".strip()
                    c_opp_lid = MANAGER_LEAGUES.get(c_opp, 63)
                    c_opp_div = LEAGUE_ID_TO_KEY.get(c_opp_lid, "CDP").split(" ")[0]
                    c_my_s, c_opp_s = None, None
                    if include_scores:
                        c_my_eval = evaluate_cup_manager_gw(clean_alias, g_num)
                        c_opp_eval = evaluate_cup_manager_gw(c_opp, current_gw if g_num == current_gw else g_num)
                        c_my_s = c_my_eval.get("score", 0)
                        c_opp_s = c_opp_eval.get("score", 0)
                    cp_obj = {
                        "gw": g_num,
                        "stage": c_stage or "Cup Tie",
                        "opponent": c_opp,
                        "opp_div": c_opp_div,
                        "my_score": c_my_s,
                        "opp_score": c_opp_s
                    }
                    break
        return lg_obj, cp_obj

    league_match, cup_match = build_gw_fixtures_for_manager(current_gw, include_scores=gw_is_live)

    # Keep the completed Gameweek's final scores visible until the upcoming Gameweek's waiver deadline passes
    prev_gw = current_gw - 1
    prev_league_match, prev_cup_match = None, None
    waiver_has_passed = bool(waiver_dt_utc and pd.Timestamp.now(tz="UTC") >= waiver_dt_utc)
    if not gw_is_live and prev_gw >= 1 and not waiver_has_passed:
        prev_league_match, prev_cup_match = build_gw_fixtures_for_manager(prev_gw, include_scores=True)

    cbw_count, cbw_at_risk = compute_cbwcbw_tracker(current_gw) if gw_is_live else (32, [])
    return {
        "manager": clean_alias,
        "div": user_div,
        "league_id": user_lid,
        "current_gw": current_gw,
        "waiver_iso": waiver_iso,
        "lineup_iso": lineup_iso,
        "gw_is_live": gw_is_live,
        "league_match": league_match,
        "cup_match": cup_match,
        "prev_gw": prev_gw if (prev_league_match or prev_cup_match) else None,
        "prev_league_match": prev_league_match,
        "prev_cup_match": prev_cup_match,
        "cbw_count": cbw_count,
        "cbw_at_risk": cbw_at_risk
    }

# ==========================================
# 2. SCORES (MATCHDAY & MANAGER SCHEDULE)
# ==========================================
@app.get("/api/live_scores")
def get_live_scores(league_id: int = 63, gw: str = "0", manager: str = "All"):
    try:
        target_gw = int(gw)
    except Exception:
        target_gw = 0

    def calc_win_prob(live1, proj1, to_play1, live2, proj2, to_play2, is_finished):
        if is_finished:
            return (100, 0) if live1 > live2 else ((0, 100) if live2 > live1 else (50, 50))
        total_left = to_play1 + to_play2
        if total_left == 0:
            diff = abs(live1 - live2)
            return ((99, 1) if diff <= 5 else (100, 0)) if live1 > live2 else (((1, 99) if diff <= 5 else (0, 100)) if live2 > live1 else (50, 50))
        prob1 = 1.0 / (1.0 + math.exp(-(proj1 - proj2) / (max(6.0, total_left * 2.8) / 1.7)))
        pct1 = max(1, min(99, int(round(prob1 * 100))))
        return pct1, 100 - pct1

    static_data = cached_fpl_static()
    league_details, _ = cached_league_data(league_id)
    all_fixtures = cached_all_fixtures()

    detected_gw, all_gws = detect_current_gw(league_details)
    current_gw = target_gw if target_gw > 0 else detected_gw
    matches = league_details.get("matches", []) if league_details else []

    pos_map = {item["id"]: item["singular_name_short"] for item in static_data["element_types"]}
    team_map = {item["id"]: item["short_name"] for item in static_data["teams"]}
    element_lookup = {item["id"]: item for item in static_data["elements"]}

    entries = league_details.get("league_entries", []) if league_details else []
    lentry_map = {e["id"]: e for e in entries}
    league_managers = sorted([
        engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
        for e in entries
    ])

    mgr_clean = str(manager).strip()
    is_mgr_mode = bool(mgr_clean and mgr_clean.lower() != "all")

    if is_mgr_mode:
        target_lentry_id = None
        for e in entries:
            alias = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
            if alias.lower() == mgr_clean.lower():
                target_lentry_id = e.get("id")
                break
        if target_lentry_id:
            target_matches = [
                m for m in matches
                if (m.get("league_entry_1") == target_lentry_id or m.get("league_entry_2") == target_lentry_id)
                and (m.get("event", 99) <= detected_gw or m.get("finished", False))
            ]
            target_matches = sorted(target_matches, key=lambda x: x.get("event", 0), reverse=True)
        else:
            target_matches = []
    else:
        target_matches = [m for m in matches if m["event"] == current_gw]

    needed_gws = sorted(list({m["event"] for m in target_matches}))
    gw_live_cache, gw_club_mins_cache, gw_fixtures_cache = {}, {}, {}

    def load_gw_context(g_num):
        l_data = cached_live_event(g_num)
        l_elems = l_data.get("elements", {}) if l_data else {}
        c_mins = {}
        for elem_str_id, e_info in l_elems.items():
            try:
                elem_obj = element_lookup.get(int(elem_str_id), {})
                if elem_obj.get("team"):
                    c_mins[elem_obj["team"]] = c_mins.get(elem_obj["team"], 0) + safe_int(e_info.get("stats", {}).get("minutes", 0))
            except Exception:
                pass
        g_fixes = [f for f in all_fixtures if f.get("event") == g_num] if all_fixtures else []
        return g_num, l_elems, c_mins, g_fixes

    with ThreadPoolExecutor(max_workers=10) as executor:
        for g_num, l_elems, c_mins, g_fixes in executor.map(load_gw_context, needed_gws):
            gw_live_cache[g_num] = l_elems
            gw_club_mins_cache[g_num] = c_mins
            gw_fixtures_cache[g_num] = g_fixes

    def process_match(m):
        m_gw = m["event"]
        live_elements = gw_live_cache.get(m_gw, {})
        club_minutes = gw_club_mins_cache.get(m_gw, {})
        gw_fixtures = gw_fixtures_cache.get(m_gw, [])

        e1 = lentry_map.get(m["league_entry_1"], {})
        e2 = lentry_map.get(m["league_entry_2"], {})
        a1 = engine.get_manager_alias(e1.get("player_first_name", ""), e1.get("player_last_name", ""))
        a2 = engine.get_manager_alias(e2.get("player_first_name", ""), e2.get("player_last_name", ""))
        is_fin = m.get("finished", False)

        p1 = cached_entry_event(e1.get("entry_id"), m_gw)
        p2 = cached_entry_event(e2.get("entry_id"), m_gw)

        s1_recs, b1_recs, t1_live, t1_proj, t1_inp, t1_ytp, t1_bp, t1_opt = full_evaluate_lineup(
            p1, live_elements, element_lookup, club_minutes, pos_map, team_map, m_gw, all_fixtures
        )
        s2_recs, b2_recs, t2_live, t2_proj, t2_inp, t2_ytp, t2_bp, t2_opt = full_evaluate_lineup(
            p2, live_elements, element_lookup, club_minutes, pos_map, team_map, m_gw, all_fixtures
        )

        t1_score = m.get("league_entry_1_points", t1_live) if is_fin else t1_live
        t2_score = m.get("league_entry_2_points", t2_live) if is_fin else t2_live
        prob1, prob2 = calc_win_prob(t1_score, t1_proj, t1_inp + t1_ytp, t2_score, t2_proj, t2_inp + t2_ytp, is_fin)

        def fmt_rem(i, y):
            if i > 0 and y > 0:
                return f"{i} in play, {y} yet to play"
            return f"{i} in play" if i > 0 else (f"{y} yet to play" if y > 0 else "0 to play")

        t1_act, t1_inact = split_squad_records(s1_recs, b1_recs)
        t2_act, t2_inact = split_squad_records(s2_recs, b2_recs)

        return {
            "gw": m_gw,
            "m1": a1, "s1": safe_int(t1_score), "p1": float(t1_proj), "r1": fmt_rem(t1_inp, t1_ytp), "pr1": prob1, "b1": safe_int(t1_bp), "opt1": safe_int(t1_opt),
            "m2": a2, "s2": safe_int(t2_score), "p2": float(t2_proj), "r2": fmt_rem(t2_inp, t2_ytp), "pr2": prob2, "b2": safe_int(t2_bp), "opt2": safe_int(t2_opt),
            "is_fin": is_fin,
            "spotlight": {
                "m1_meta": {"score": safe_int(t1_score), "bench": safe_int(t1_bp), "opt": safe_int(t1_opt)},
                "m2_meta": {"score": safe_int(t2_score), "bench": safe_int(t2_bp), "opt": safe_int(t2_opt)},
                "progression": make_progression_payload(a1, a2, t1_act, t2_act, gw_fixtures, team_map),
                "pitch_m1": make_pitch_payload(t1_act, t1_inact),
                "pitch_m2": make_pitch_payload(t2_act, t2_inact),
                "table_m1": make_table_payload(s1_recs, b1_recs),
                "table_m2": make_table_payload(s2_recs, b2_recs)
            }
        }

    with ThreadPoolExecutor(max_workers=10) as executor:
        results = list(executor.map(process_match, target_matches))

    return {
        "gw": current_gw,
        "detected_gw": detected_gw,
        "all_gws": all_gws,
        "managers": league_managers,
        "selected_manager": mgr_clean if is_mgr_mode else "All",
        "matches": results
    }

# ==========================================
# 3. EPL SCORES & LINEUPS (PULSE + ESPN + FPL)
# ==========================================
def _team_matches_code(short_code, team_obj):
    if not short_code or not isinstance(team_obj, dict):
        return False
    code_up = str(short_code).strip().upper()
    kw = CLUB_SEARCH_KEYWORDS.get(code_up, code_up.lower())
    club_obj = team_obj.get("club", {}) if isinstance(team_obj.get("club"), dict) else {}
    abbr = str(club_obj.get("abbr") or team_obj.get("abbreviation") or "").strip().upper()
    if abbr and abbr == code_up:
        return True
    combined_names = " ".join([
        str(team_obj.get("name") or ""),
        str(team_obj.get("shortName") or ""),
        str(team_obj.get("displayName") or ""),
        str(team_obj.get("shortDisplayName") or ""),
        str(club_obj.get("name") or ""),
        str(club_obj.get("shortName") or "")
    ]).lower()
    return kw in combined_names

@ttl_cache(86400)
def get_pulse_active_season_id():
    try:
        s_url = "https://footballapi.pulselive.com/football/competitions/1/compseasons?page=0&pageSize=100"
        s_resp = requests.get(s_url, headers=PULSE_HEADERS, timeout=4)
        if s_resp.status_code == 200:
            seasons = s_resp.json().get("content", [])
            for s in seasons:
                if "2026/27" in str(s.get("label", "")):
                    return int(float(s.get("id")))
            if seasons:
                return int(max(seasons, key=lambda x: float(x.get("id", 0)))["id"])
    except Exception:
        pass
    return None

@ttl_cache(60)
def get_pulse_active_fixtures_list(event_num=None):
    season_id = get_pulse_active_season_id()
    season_param = f"&compSeasons={season_id}" if season_id else ""
    gw_page = max(0, (int(event_num) - 1) // 4) if event_num else 1
    search_urls = [
        f"https://footballapi.pulselive.com/football/fixtures?comps=1{season_param}&statuses=U,L&sort=asc&page=0&pageSize=40",
        f"https://footballapi.pulselive.com/football/fixtures?comps=1{season_param}&sort=asc&page={gw_page}&pageSize=40",
        f"https://footballapi.pulselive.com/football/fixtures?comps=1{season_param}&statuses=C&sort=desc&page=0&pageSize=40"
    ]
    all_fixes, seen_ids = [], set()
    for url in search_urls:
        try:
            r = requests.get(url, headers=PULSE_HEADERS, timeout=4)
            if r.status_code == 200:
                for fix in r.json().get("content", []):
                    f_id = fix.get("id")
                    if f_id and f_id not in seen_ids:
                        seen_ids.add(f_id)
                        all_fixes.append(fix)
        except Exception:
            continue
    return all_fixes

def get_pulse_fixture_id(home_short, away_short, event_num=None):
    for fix in get_pulse_active_fixtures_list(event_num):
        teams = fix.get("teams", [])
        if len(teams) == 2:
            if _team_matches_code(home_short, teams[0].get("team", {})) and _team_matches_code(away_short, teams[1].get("team", {})):
                return int(float(fix.get("id")))
    return None

@ttl_cache(60)
def fetch_pulse_fixture_details(pulse_id):
    try:
        resp = requests.get(f"https://footballapi.pulselive.com/football/fixtures/{pulse_id}", headers=PULSE_HEADERS, timeout=4)
        if resp.status_code == 200:
            return resp.json()
    except Exception:
        pass
    return None

@ttl_cache(120)
def get_espn_scoreboard():
    try:
        sb_resp = requests.get("https://site.api.espn.com/apis/site/v2/sports/soccer/eng.1/scoreboard", timeout=2.5)
        if sb_resp.status_code == 200:
            return sb_resp.json().get("events", [])
    except Exception:
        pass
    return []

@ttl_cache(180)
def fetch_espn_fixture_summary(event_id):
    try:
        sum_resp = requests.get(f"https://site.api.espn.com/apis/site/v2/sports/soccer/eng.1/summary?event={event_id}", timeout=2.5)
        if sum_resp.status_code == 200:
            return sum_resp.json()
    except Exception:
        pass
    return None

@ttl_cache(120)
@ttl_cache(120)
def _fetch_espn_lineup_backup(home_short, away_short):
    pos_order_map = {"GKP": 1, "DEF": 2, "MID": 3, "FWD": 4}
    events = get_espn_scoreboard()
    target_event_id = None
    for ev in events:
        comps = ev.get("competitions", [])
        if comps:
            competitors = comps[0].get("competitors", [])
            home_comp = next((c for c in competitors if c.get("homeAway") == "home"), {})
            away_comp = next((c for c in competitors if c.get("homeAway") == "away"), {})
            if _team_matches_code(home_short, home_comp.get("team", {})) and _team_matches_code(away_short, away_comp.get("team", {})):
                target_event_id = ev.get("id")
                break
    if not target_event_id:
        return None
    sum_data = fetch_espn_fixture_summary(target_event_id)
    if not sum_data or len(sum_data.get("rosters", [])) < 2:
        return None

    def is_espn_sub(e_obj, key):
        val = e_obj.get(key)
        if isinstance(val, dict):
            return bool(val.get("didSub", False))
        if isinstance(val, bool):
            return val
        for pl in (e_obj.get("plays") or []):
            if isinstance(pl, dict) and pl.get(key) is True:
                return True
        return False

    def parse_espn_roster(r_obj):
        starters, subs_used, subs_unused = [], [], []
        for entry in r_obj.get("roster", []):
            ath = entry.get("athlete", {})
            name = ath.get("displayName") or ath.get("shortName") or "Unknown"
            raw_num = entry.get("jersey") or ath.get("jersey")
            num_str = f"#{raw_num} " if raw_num and str(raw_num).strip() not in ["-", "None", ""] else ""
            pos_raw = str(entry.get("position", {}).get("abbreviation", "M")).upper()
            if "G" in pos_raw:
                clean_pos = "GKP"
            elif any(k in pos_raw for k in ["D", "B", "CB", "LB", "RB", "WB"]):
                clean_pos = "DEF"
            elif any(k in pos_raw for k in ["F", "ST", "CF", "LW", "RW"]):
                clean_pos = "FWD"
            else:
                clean_pos = "MID"
            capt = " (C)" if entry.get("captain", False) else ""
            if entry.get("starter", False):
                sub_tag = " <span style='color:#f43f5e; font-weight:700;'>▼</span>" if is_espn_sub(entry, "subbedOut") else ""
                starters.append((pos_order_map.get(clean_pos, 3), f"{num_str}<b>{name}</b>{capt} • <i>{clean_pos}</i>{sub_tag}"))
            else:
                if is_espn_sub(entry, "subbedIn"):
                    subs_used.append(f"{num_str}<b>{name}</b> • <i>{clean_pos}</i> <span style='color:#22c55e; font-weight:800;'>▲</span>")
                else:
                    subs_unused.append(f"{num_str}{name} ({clean_pos})")
        return [s[1] for s in sorted(starters, key=lambda x: x[0])], subs_used, subs_unused

    rosters = sum_data.get("rosters", [])
    home_r = next((r for r in rosters if r.get("homeAway") == "home"), rosters[0])
    away_r = next((r for r in rosters if r.get("homeAway") == "away"), rosters[1])
    h_s, h_u, h_un = parse_espn_roster(home_r)
    a_s, a_u, a_un = parse_espn_roster(away_r)
    if len(h_s) >= 11 or len(a_s) >= 11:
        return {
            "has_lineups": True,
            "h_starters": h_s, "h_subs_used": h_u, "h_subs_unused": h_un,
            "a_starters": a_s, "a_subs_used": a_u, "a_subs_unused": a_un
        }
    return None

def build_epl_pitch_payload_from_lists(starters_list, subs_used_list, subs_unused_list, club_short, team_id, live_elements, element_lookup, is_started=False, is_finished=False):
    club_fpl_players = []
    if element_lookup and team_id:
        for eid, raw_elem in element_lookup.items():
            if raw_elem.get("team") == team_id:
                e_info = (live_elements or {}).get(str(eid)) or (live_elements or {}).get(eid) or {}
                club_fpl_players.append((raw_elem, e_info))

    def _norm_str(s):
        import unicodedata
        return "".join(c for c in unicodedata.normalize("NFD", str(s).lower()) if unicodedata.category(c) != "Mn")

    used_fpl_ids = set()
    match_active = bool(is_started or is_finished)

    def parse_entry(entry_str, is_sub=False, sub_action=""):
        clean = re.sub(r"<[^>]*>", "", str(entry_str)).strip()
        espn_pos = "MID"
        left_part = clean
        if "•" in clean:
            parts = clean.split("•")
            left_part = parts[0].strip()
            raw_pos = parts[1].replace("*", "").strip() if len(parts) > 1 else "MID"
            espn_pos = "GKP" if "GK" in raw_pos else ("DEF" if "DEF" in raw_pos else ("FWD" if "FWD" in raw_pos else "MID"))
        else:
            for cand in ["GKP", "DEF", "MID", "FWD", "GK"]:
                if f"({cand})" in clean or f"*{cand}*" in clean:
                    espn_pos = "GKP" if "GK" in cand else cand
                    left_part = clean.replace(f"({cand})", "").replace(f"*{cand}*", "").strip()
                    break

        name = left_part
        if name.startswith("#"):
            parts_num = name.split(" ", 1)
            name = parts_num[1] if len(parts_num) > 1 else parts_num[0]
        name = re.sub(r"[▼▲].*$", "", name).replace("**", "").replace("(C)", "").strip()

        eff_sub_action = sub_action if match_active else ""

        rec = {
            "Player": name, "Pos": espn_pos, "fpl_pos": espn_pos, "Club": club_short, "Opp": "",
            "Pts": 0, "Proj": 0.0, "Mins": 0, "State": "FT",
            "G": 0, "A": 0, "CS": 0, "GC": 0, "Bonus": 0, "Saves": 0,
            "Penalties_Saved": 0, "Penalties_Missed": 0, "YC": 0, "RC": 0,
            "DEFCON_Achieved": False, "sub_action": eff_sub_action, "status": "a", "chance_of_playing_next_round": 100
        }

        name_norm = _norm_str(name)
        name_words = [w for w in re.split(r"[^a-z0-9]+", name_norm) if w]
        name_last = name_words[-1] if name_words else ""
        name_first = name_words[0] if name_words else ""

        best_score = 0
        matched_pair = None
        for raw_elem, e_info in club_fpl_players:
            eid = raw_elem.get("id")
            if eid in used_fpl_ids:
                continue
            p_type = raw_elem.get("element_type", 3)
            fpl_pos = {1: "GKP", 2: "DEF", 3: "MID", 4: "FWD"}.get(p_type, "MID")

            # Strict GK isolation: never match a GK to an outfield player (e.g. James Trafford -> Dan James)
            if espn_pos == "GKP" and fpl_pos != "GKP":
                continue
            if espn_pos != "GKP" and fpl_pos == "GKP":
                continue

            wn = _norm_str(raw_elem.get("web_name", ""))
            fn_first = _norm_str(raw_elem.get("first_name", ""))
            fn_second = _norm_str(raw_elem.get("second_name", ""))
            full_n = f"{fn_first} {fn_second}".strip()

            score = 0
            if full_n and full_n == name_norm:
                score = 100
            elif wn and wn == name_norm:
                score = 95
            elif fn_second and fn_second == name_norm:
                score = 92
            elif name_last and (name_last == wn or name_last == fn_second):
                if name_first and fn_first and (name_first == fn_first or name_first[0] == fn_first[0]):
                    score = 88
                elif len(name_words) == 1:
                    score = 85
                else:
                    score = 72
            elif wn and len(wn) >= 4 and wn in name_words:
                if len(name_words) == 1 or wn != name_first or (fn_second and fn_second in name_words):
                    score = 65
            elif fn_second and len(fn_second) >= 4 and fn_second in name_words:
                if len(name_words) == 1 or fn_second != name_first:
                    score = 60

            if score > best_score:
                best_score = score
                matched_pair = (raw_elem, e_info)

        if matched_pair and best_score >= 55:
            raw_elem, e_info = matched_pair
            used_fpl_ids.add(raw_elem.get("id"))
            st_dict = e_info.get("stats", {}) if isinstance(e_info, dict) else {}
            exp_raw = e_info.get("explain", []) if isinstance(e_info, dict) else []
            p_type = raw_elem.get("element_type", 3)
            fpl_pos = {1: "GKP", 2: "DEF", 3: "MID", 4: "FWD"}.get(p_type, espn_pos)
            final_pos = "GKP" if (espn_pos == "GKP" or fpl_pos == "GKP") else (espn_pos if espn_pos in ("DEF", "FWD") else (fpl_pos if fpl_pos in ("DEF", "FWD") else "MID"))
            rec.update({
                "Player": str(raw_elem.get("web_name", name)),
                "Pos": final_pos,
                "fpl_pos": fpl_pos,
                "Pts": safe_int(st_dict.get("total_points", 0)),
                "Mins": safe_int(st_dict.get("minutes", 0)),
                "G": safe_int(st_dict.get("goals_scored", 0)),
                "A": safe_int(st_dict.get("assists", 0)),
                "CS": safe_int(st_dict.get("clean_sheets", 0)),
                "GC": safe_int(st_dict.get("goals_conceded", 0)),
                "Bonus": safe_int(st_dict.get("bonus", 0)),
                "Saves": safe_int(st_dict.get("saves", 0)),
                "YC": safe_int(st_dict.get("yellow_cards", 0)),
                "RC": safe_int(st_dict.get("red_cards", 0)),
                "Penalties_Saved": safe_int(st_dict.get("penalties_saved", 0)),
                "Penalties_Missed": safe_int(st_dict.get("penalties_missed", 0)),
                "DEFCON_Achieved": extract_defcon_flag(st_dict, exp_raw, p_type)
            })
        return rec

    s_recs = [parse_entry(s, is_sub=False, sub_action=("Subbed Off" if "▼" in str(s) else "")) for s in starters_list]
    b_recs = [parse_entry(su, is_sub=True, sub_action="Subbed On") for su in subs_used_list] + [parse_entry(sun, is_sub=True, sub_action="") for sun in subs_unused_list]

    # Live FPL minutes sub detection (only once the match has kicked off)
    if match_active:
        subs_on_count = 0
        for b in b_recs:
            if b["sub_action"] == "Subbed On" or safe_int(b.get("Mins", 0)) > 0:
                b["sub_action"] = "Subbed On"
                subs_on_count += 1
        max_s_mins = max([safe_int(s.get("Mins", 0)) for s in s_recs], default=0)
        if subs_on_count > 0 and max_s_mins > 0:
            already_off = sum(1 for s in s_recs if s["sub_action"] == "Subbed Off")
            needed_off = max(0, subs_on_count - already_off)
            if needed_off > 0:
                candidates = sorted(
                    [s for s in s_recs if s["sub_action"] != "Subbed Off" and 0 < safe_int(s.get("Mins", 0)) < (max_s_mins - 1) and safe_int(s.get("RC", 0)) == 0],
                    key=lambda x: safe_int(x.get("Mins", 0))
                )
                for c in candidates[:needed_off]:
                    c["sub_action"] = "Subbed Off"

    # Guarantee 4 distinct lines on every pitch: 1 GKP, 3-5 DEF, 2-5 MID, 1-3 FWD
    gkps = [r for r in s_recs if r["Pos"] == "GKP"]
    if not gkps and s_recs:
        s_recs[0]["Pos"] = "GKP"
    elif len(gkps) > 1:
        for r in gkps[1:]:
            r["Pos"] = r.get("fpl_pos") if r.get("fpl_pos") in ("DEF", "MID", "FWD") else "DEF"

    defs = [r for r in s_recs if r["Pos"] == "DEF"]
    if len(defs) < 3:
        for r in [x for x in s_recs if x["Pos"] == "MID"]:
            if len(defs) >= 3:
                break
            r["Pos"] = "DEF"
            defs.append(r)
    elif len(defs) > 5:
        for r in defs[5:]:
            r["Pos"] = "MID"

    fwds = [r for r in s_recs if r["Pos"] == "FWD"]
    if len(fwds) == 0:
        mids = [r for r in s_recs if r["Pos"] == "MID"]
        if mids:
            mids[-1]["Pos"] = "FWD"

    mids = [r for r in s_recs if r["Pos"] == "MID"]
    while len(mids) > 5:
        mids[-1]["Pos"] = "FWD"
        mids.pop()

    b_recs = sorted(b_recs, key=lambda x: (0 if x.get("sub_action") == "Subbed On" else 1, POS_ORDER.get(str(x.get("Pos", "")), 99)))
    return make_pitch_payload(s_recs, b_recs)

def fetch_epl_match_lineup(f_obj, home_short, away_short, live_elements, element_lookup, event_num):
    is_started = f_obj.get("started", False)
    is_finished = f_obj.get("finished", False) or f_obj.get("finished_provisional", False)
    kickoff_time = f_obj.get("kickoff_time")
    home_team_id = f_obj.get("team_h")
    away_team_id = f_obj.get("team_a")
    match_minute = f_obj.get("minutes", 90 if is_finished else 45)

    is_within_window = is_started or is_finished
    if not is_within_window and kickoff_time:
        try:
            ko_dt = pd.to_datetime(kickoff_time)
            now_dt = pd.Timestamp.now(tz=ko_dt.tz) if ko_dt.tz else pd.Timestamp.utcnow()
            if (ko_dt - now_dt).total_seconds() <= 5400:
                is_within_window = True
        except Exception:
            is_within_window = True

    if not is_within_window:
        return {"has_lineups": False}

    raw_lineup = None
    base_espn = _fetch_espn_lineup_backup(home_short, away_short)
    if base_espn and base_espn.get("has_lineups"):
        raw_lineup = dict(base_espn)

    if not raw_lineup and live_elements and element_lookup and home_team_id and away_team_id:
        def extract_squad(target_club_id):
            club_players = []
            for elem_str_id, e_info in live_elements.items():
                try:
                    eid = int(elem_str_id)
                except Exception:
                    continue
                p_obj = element_lookup.get(eid, {})
                if p_obj.get("team") == target_club_id:
                    stats = e_info.get("stats", {}) if isinstance(e_info, dict) else {}
                    pos_id = p_obj.get("element_type", 1)
                    club_players.append({
                        "id": eid, "name": p_obj.get("web_name", "Unknown"),
                        "pos": {1: "GKP", 2: "DEF", 3: "MID", 4: "FWD"}.get(pos_id, "MID"),
                        "pos_rank": pos_id, "mins": safe_int(stats.get("minutes", 0)),
                        "pts": safe_int(stats.get("total_points", 0)),
                        "status": p_obj.get("status", "a"),
                        "chance": p_obj.get("chance_of_playing_next_round")
                    })
            played = [p for p in club_players if p["mins"] > 0]
            if not played:
                return [], [], []
            gkps_played = [p for p in played if p["pos"] == "GKP"]
            outfield_played = [p for p in played if p["pos"] != "GKP"]
            starting_gk = sorted(gkps_played, key=lambda x: x["mins"], reverse=True)[:1] if gkps_played else []
            other_gks = [p for p in gkps_played if p not in starting_gk]
            sorted_out = sorted(outfield_played, key=lambda x: x["mins"], reverse=True)
            starters_sorted = sorted(starting_gk + sorted_out[:10], key=lambda x: (x["pos_rank"], -x["mins"]))
            eff_full = max([p["mins"] for p in starters_sorted]) if starters_sorted else match_minute

            s_fmt = [f"<b>{p['name']}</b> • <i>{p['pos']}</i> ({p['mins']}', {p['pts']} pts)" + (f" <span style='color:#f43f5e; font-weight:700;'>▼ {p['mins']}'</span>" if p["mins"] < eff_full else "") for p in starters_sorted]
            u_sorted = sorted(other_gks + sorted_out[10:], key=lambda x: (x["pos_rank"], -x["mins"]))
            u_fmt = [f"<b>{p['name']}</b> • <i>{p['pos']}</i> ({p['mins']}', {p['pts']} pts) <span style='color:#22c55e; font-weight:800;'>▲ {max(1, eff_full - p['mins'])}'</span>" for p in u_sorted]
            played_ids = {p["id"] for p in played}
            unplayed = sorted([p for p in club_players if p["id"] not in played_ids and p["status"] not in ["i", "s", "u"]], key=lambda x: x["pos_rank"])[:9]
            un_fmt = [f"{p['name']} ({p['pos']})" for p in unplayed]
            return s_fmt, u_fmt, un_fmt

        h_s, h_u, h_un = extract_squad(home_team_id)
        a_s, a_u, a_un = extract_squad(away_team_id)
        if h_s or a_s:
            raw_lineup = {
                "has_lineups": True,
                "h_starters": h_s, "h_subs_used": h_u, "h_subs_unused": h_un,
                "a_starters": a_s, "a_subs_used": a_u, "a_subs_unused": a_un
            }

    if raw_lineup and raw_lineup.get("has_lineups"):
        raw_lineup["pitch_h"] = build_epl_pitch_payload_from_lists(
            raw_lineup["h_starters"], raw_lineup["h_subs_used"], raw_lineup["h_subs_unused"],
            home_short, home_team_id, live_elements, element_lookup, is_started, is_finished
        )
        raw_lineup["pitch_a"] = build_epl_pitch_payload_from_lists(
            raw_lineup["a_starters"], raw_lineup["a_subs_used"], raw_lineup["a_subs_unused"],
            away_short, away_team_id, live_elements, element_lookup, is_started, is_finished
        )
        return raw_lineup

    return {"has_lineups": False}

_GOAL_CHAR_FOLD = str.maketrans({
    "ø": "o", "ö": "o", "ð": "d", "đ": "d", "ł": "l", "ß": "ss", "æ": "ae", "œ": "oe", "þ": "th"
})

def _norm_goal_str(s):
    import unicodedata
    low = str(s or "").lower().translate(_GOAL_CHAR_FOLD)
    decomposed = "".join(c for c in unicodedata.normalize("NFD", low) if unicodedata.category(c) != "Mn")
    return re.sub(r"[^a-z0-9\s]", " ", decomposed).strip()

def _clean_goal_min(raw_clock):
    s = str(raw_clock or "").strip()
    if not s:
        return ""
    s = re.sub(r"'00\b", "'", s)
    s = re.sub(r"\s*\+\s*", "+", s).replace("'+", "+")
    m = re.search(r"(\d+(?:\+\d+)?)", s)
    return f"{m.group(1)}'" if m else ""

def _match_scorer_to_fpl_eid(scorer_name, club_elems, priority_eids=None):
    s_norm = _norm_goal_str(scorer_name)
    if not s_norm:
        return None
    s_words = [w for w in s_norm.split() if w]
    s_last = s_words[-1] if s_words else ""
    s_first = s_words[0] if s_words else ""

    best_eid = None
    best_score = 0
    for eid, raw_elem in club_elems:
        wn = _norm_goal_str(raw_elem.get("web_name", ""))
        fn1 = _norm_goal_str(raw_elem.get("first_name", ""))
        fn2 = _norm_goal_str(raw_elem.get("second_name", ""))
        full_n = f"{fn1} {fn2}".strip()
        rev_n = f"{fn2} {fn1}".strip()
        wn_words = [w for w in wn.split() if w]
        fn2_words = [w for w in fn2.split() if w]
        wn_last = wn_words[-1] if wn_words else ""
        fn2_last = fn2_words[-1] if fn2_words else ""

        score = 0
        if (full_n and full_n == s_norm) or (rev_n and rev_n == s_norm):
            score = 100
        elif wn and wn == s_norm:
            score = 96
        elif fn2 and fn2 == s_norm:
            score = 94
        elif s_last and (s_last == wn or s_last == wn_last or s_last == fn2_last):
            if s_first and fn1 and (s_first == fn1 or s_first[0] == fn1[0]):
                score = 92
            elif len(s_words) == 1:
                score = 88
            else:
                score = 76
        elif fn2 and len(fn2) >= 3 and fn2 in s_words:
            score = 86
        elif s_last and s_last in fn2_words and len(s_last) >= 4:
            score = 84 if (s_first and fn1 and s_first[0] == fn1[0]) else 72
        elif wn and len(wn) >= 4 and wn in s_words and (len(s_words) == 1 or wn != s_first):
            score = 68

        if score >= 65 and priority_eids and eid in priority_eids:
            score += 5

        if score > best_score:
            best_score = score
            best_eid = eid

    return best_eid if best_score >= 65 else None

@ttl_cache(45)
def get_espn_scoreboard_by_dates(date_range_str: str):
    if not date_range_str:
        return get_espn_scoreboard()
    try:
        url = f"https://site.api.espn.com/apis/site/v2/sports/soccer/eng.1/scoreboard?dates={date_range_str}&limit=50"
        sb_resp = requests.get(url, timeout=3.0)
        if sb_resp.status_code == 200:
            return sb_resp.json().get("events", [])
    except Exception:
        pass
    return get_espn_scoreboard()

def _extract_fixture_goal_minutes(h_short, a_short, h_id, a_id, event_num, espn_events, element_lookup, h_goal_eids, a_goal_eids):
    h_club_elems = [(eid, el) for eid, el in element_lookup.items() if el.get("team") == h_id]
    a_club_elems = [(eid, el) for eid, el in element_lookup.items() if el.get("team") == a_id]
    mins_by_eid = {}

    # 1. Primary: ESPN Scoreboard competition details (covers live & historical GWs in 1 call)
    for ev in (espn_events or []):
        comps = ev.get("competitions", [])
        if not comps:
            continue
        comp = comps[0]
        competitors = comp.get("competitors", [])
        home_comp = next((c for c in competitors if c.get("homeAway") == "home"), {})
        away_comp = next((c for c in competitors if c.get("homeAway") == "away"), {})
        if _team_matches_code(h_short, home_comp.get("team", {})) and _team_matches_code(a_short, away_comp.get("team", {})):
            h_espn_tid = str(home_comp.get("team", {}).get("id", ""))
            a_espn_tid = str(away_comp.get("team", {}).get("id", ""))
            for det in (comp.get("details") or []):
                is_goal = bool(det.get("scoringPlay")) or ("goal" in str(det.get("type", {}).get("text", "")).lower())
                if not is_goal or bool(det.get("ownGoal", False)):
                    continue
                min_lbl = _clean_goal_min((det.get("clock") or {}).get("displayValue", ""))
                athletes = det.get("athletesInvolved") or []
                if not min_lbl or not athletes:
                    continue
                a_info = athletes[0] if isinstance(athletes[0], dict) else {}
                raw_name = a_info.get("displayName") or a_info.get("fullName") or a_info.get("shortName") or ""
                det_tid = str((det.get("team") or {}).get("id", ""))
                if det_tid == h_espn_tid:
                    m_eid = _match_scorer_to_fpl_eid(raw_name, h_club_elems, h_goal_eids)
                elif det_tid == a_espn_tid:
                    m_eid = _match_scorer_to_fpl_eid(raw_name, a_club_elems, a_goal_eids)
                else:
                    m_eid = _match_scorer_to_fpl_eid(raw_name, h_club_elems + a_club_elems, h_goal_eids | a_goal_eids)
                if m_eid and min_lbl not in mins_by_eid.setdefault(m_eid, []):
                    mins_by_eid[m_eid].append(min_lbl)
            break

    if mins_by_eid:
        return mins_by_eid

    # 2. Fallback: Premier League PulseLive fixture events
    pulse_id = get_pulse_fixture_id(h_short, a_short, event_num)
    if pulse_id:
        p_data = fetch_pulse_fixture_details(pulse_id)
        if isinstance(p_data, dict):
            person_names = {}
            for tl in (p_data.get("teamLists") or []):
                for p in (tl.get("lineup") or []) + (tl.get("substitutes") or []):
                    pid = p.get("id")
                    disp = (p.get("name") or {}).get("display")
                    if pid and disp:
                        person_names[int(float(pid))] = str(disp)
            p_teams = p_data.get("teams") or []
            h_pulse_tid = safe_int(((p_teams[0] if len(p_teams) > 0 else {}).get("team") or {}).get("id"))
            a_pulse_tid = safe_int(((p_teams[1] if len(p_teams) > 1 else {}).get("team") or {}).get("id"))
            for ev in (p_data.get("events") or []):
                ev_type = str(ev.get("type", "")).upper()
                if ev_type not in ("G", "P"):
                    continue
                pid = safe_int(ev.get("personId"))
                raw_name = person_names.get(pid, "")
                raw_clk = (ev.get("clock") or {}).get("label") or (ev.get("time") or {}).get("label") or ""
                min_lbl = _clean_goal_min(raw_clk)
                if not raw_name or not min_lbl:
                    continue
                ev_tid = safe_int(ev.get("teamId"))
                if ev_tid == h_pulse_tid:
                    m_eid = _match_scorer_to_fpl_eid(raw_name, h_club_elems, h_goal_eids)
                elif ev_tid == a_pulse_tid:
                    m_eid = _match_scorer_to_fpl_eid(raw_name, a_club_elems, a_goal_eids)
                else:
                    m_eid = _match_scorer_to_fpl_eid(raw_name, h_club_elems + a_club_elems, h_goal_eids | a_goal_eids)
                if m_eid and min_lbl not in mins_by_eid.setdefault(m_eid, []):
                    mins_by_eid[m_eid].append(min_lbl)

    return mins_by_eid

@app.get("/api/epl_scores")
def get_epl_scores(gw: str = "0", force: int = 0):
    try:
        target_gw = int(gw)
    except Exception:
        target_gw = 0

    if force == 1:
        for k in list(_MEMORY_CACHE.keys()):
            if k[0] in ("cached_epl_fixtures", "cached_live_event", "cached_all_fixtures", "get_espn_scoreboard_by_dates"):
                _MEMORY_CACHE.pop(k, None)

    static_data = cached_fpl_static()
    league_details, _ = cached_league_data(63)
    detected_gw, all_gws = detect_current_gw(league_details)
    selected_gw = target_gw if target_gw > 0 else detected_gw

    team_name_map = {item["id"]: item["name"] for item in static_data["teams"]}
    team_short_map = {item["id"]: item["short_name"] for item in static_data["teams"]}
    element_lookup = {item["id"]: item for item in static_data["elements"]}

    fixtures = cached_epl_fixtures(selected_gw) or []
    live_event_data = cached_live_event(selected_gw)
    live_elements = live_event_data.get("elements", {}) if live_event_data else {}

    ko_dates = []
    for fx in fixtures:
        if fx.get("kickoff_time"):
            try:
                ko_dates.append(pd.to_datetime(fx["kickoff_time"]))
            except Exception:
                pass
    if ko_dates:
        d_start = (min(ko_dates) - pd.Timedelta(days=1)).strftime("%Y%m%d")
        d_end = (max(ko_dates) + pd.Timedelta(days=1)).strftime("%Y%m%d")
        espn_gw_events = get_espn_scoreboard_by_dates(f"{d_start}-{d_end}")
    else:
        espn_gw_events = get_espn_scoreboard() if selected_gw == detected_gw else []

    def process_epl_fixture(f):
        h_id, a_id = f.get("team_h"), f.get("team_a")
        h_name = team_name_map.get(h_id, "Home")
        a_name = team_name_map.get(a_id, "Away")
        h_short = team_short_map.get(h_id, "H")
        a_short = team_short_map.get(a_id, "A")
        is_finished = f.get("finished", False) or f.get("finished_provisional", False)
        is_started = f.get("started", False)
        h_score = safe_int(f.get("team_h_score", 0))
        a_score = safe_int(f.get("team_a_score", 0))

        if is_finished:
            status_text, status_color = "FT", "#94a3b8"
        elif is_started:
            status_text, status_color = f"LIVE {f.get('minutes', 0)}'", "#f59e0b"
        else:
            ko = f.get("kickoff_time")
            try:
                status_text = pd.to_datetime(ko).strftime("%a %d %b, %H:%M") if ko else "Upcoming"
            except Exception:
                status_text = ko[11:16] if ko else "Upcoming"
            status_color = "#cbd5e1"

        def get_club_stat_entries(ident, team_id, side_key=None):
            if not is_started:
                return []
            if side_key in ("h", "a"):
                for st_block in (f.get("stats") or []):
                    if isinstance(st_block, dict) and st_block.get("identifier") == ident:
                        side_items = st_block.get(side_key) or []
                        if side_items:
                            fx_entries = []
                            for item in side_items:
                                eid = safe_int(item.get("element"))
                                val = safe_int(item.get("value", 0))
                                if eid and val > 0:
                                    elem_obj = element_lookup.get(eid, {})
                                    fx_entries.append((eid, elem_obj.get("web_name", "Unknown"), val))
                            return sorted(fx_entries, key=lambda x: (-x[2], x[1].lower()))

            out_entries = []
            if not live_elements:
                return out_entries
            for elem_str_id, e_data in live_elements.items():
                if not isinstance(e_data, dict):
                    continue
                try:
                    eid = int(elem_str_id)
                except Exception:
                    continue
                elem_obj = element_lookup.get(eid, {})
                if elem_obj.get("team") == team_id:
                    val = safe_int(e_data.get("stats", {}).get(ident, 0))
                    if val > 0:
                        out_entries.append((eid, elem_obj.get("web_name", "Unknown"), val))
            return sorted(out_entries, key=lambda x: (-x[2], x[1].lower()))

        def resolve_defcon_achieved(team_id):
            achieved = []
            if not is_started or not live_elements:
                return achieved
            for elem_str_id, e_data in live_elements.items():
                if not isinstance(e_data, dict):
                    continue
                try:
                    elem_obj = element_lookup.get(int(elem_str_id), {})
                    if elem_obj.get("team") == team_id:
                        p_name = elem_obj.get("web_name", "Unknown")
                        p_pos = elem_obj.get("element_type", 1)
                        if extract_defcon_flag(e_data.get("stats", {}), e_data.get("explain", []), p_pos) and p_name not in achieved:
                            achieved.append(p_name)
                except Exception:
                    pass
            return achieved

        h_goals_raw = get_club_stat_entries("goals_scored", h_id, "h")
        a_goals_raw = get_club_stat_entries("goals_scored", a_id, "a")
        goal_mins_map = {}
        if is_started and (h_goals_raw or a_goals_raw):
            goal_mins_map = _extract_fixture_goal_minutes(
                h_short, a_short, h_id, a_id, selected_gw, espn_gw_events, element_lookup,
                {eid for eid, _, _ in h_goals_raw},
                {eid for eid, _, _ in a_goals_raw}
            )

        def build_side_events(side, team_id, opp_score):
            lines = []
            goals = h_goals_raw if side == "h" else a_goals_raw
            assists = get_club_stat_entries("assists", team_id, side)
            saves = get_club_stat_entries("saves", team_id, side)
            og = get_club_stat_entries("own_goals", team_id, side)
            pmiss = get_club_stat_entries("penalties_missed", team_id, side)
            psaved = get_club_stat_entries("penalties_saved", team_id, side)
            dc_hit = resolve_defcon_achieved(team_id)

            cs_players = []
            if is_started and live_elements and opp_score == 0:
                for elem_id_str, e_data in live_elements.items():
                    try:
                        elem_obj = element_lookup.get(int(elem_id_str), {})
                        if elem_obj.get("team") == team_id and elem_obj.get("element_type") in [1, 2] and safe_int(e_data.get("stats", {}).get("clean_sheets", 0)) > 0:
                            cs_players.append(elem_obj.get("web_name", "Unknown"))
                    except Exception:
                        pass

            if goals:
                fmt_goals = []
                for eid, n, v in goals:
                    g_mins = goal_mins_map.get(eid, [])
                    if g_mins:
                        fmt_goals.append(f"{n} ({', '.join(g_mins)})")
                    else:
                        fmt_goals.append(f"{n} ({v})" if v > 1 else n)
                lines.append("⚽ <b>Goals:</b> " + ", ".join(fmt_goals))
            if assists: lines.append("🎯 <b>Assists:</b> " + ", ".join([f"{n} ({v})" if v > 1 else n for _, n, v in assists]))
            if dc_hit: lines.append("<span style='color:#22c55e;'>🔰 <b>DEFCON (+2 pts):</b> " + ", ".join(dc_hit) + "</span>")
            if cs_players: lines.append("🛡️ <b>Clean Sheets:</b> " + ", ".join(cs_players))
            if saves: lines.append("🧤 <b>Saves:</b> " + ", ".join([f"{n} ({v} saves)" for _, n, v in saves]))
            if og: lines.append("<span style='color:#ef4444;'>🛑 <b>Own Goals:</b> " + ", ".join([f"{n} ({v})" if v > 1 else n for _, n, v in og]) + "</span>")
            if pmiss: lines.append("<span style='color:#ef4444;'>❌ <b>Penalties Missed:</b> " + ", ".join([f"{n} ({v})" if v > 1 else n for _, n, v in pmiss]) + "</span>")
            if psaved: lines.append("<span style='color:#22c55e;'>🧤 <b>Penalties Saved:</b> " + ", ".join([f"{n} ({v})" if v > 1 else n for _, n, v in psaved]) + "</span>")
            return lines

        # BPS Ranking (Directly from Draft live_elements)
        bps_list = []
        if is_started and live_elements:
            for elem_str_id, e_data in live_elements.items():
                if not isinstance(e_data, dict):
                    continue
                try:
                    eid = int(elem_str_id)
                except Exception:
                    continue
                p_elem = element_lookup.get(eid, {})
                if p_elem.get("team") not in (h_id, a_id):
                    continue
                e_stats = e_data.get("stats", {}) if isinstance(e_data.get("stats"), dict) else {}
                if safe_int(e_stats.get("minutes", 0)) <= 0:
                    continue
                bps_val = safe_int(e_stats.get("bps", 0))
                bps_list.append({
                    "element": eid,
                    "player": p_elem.get("web_name", "Unknown"),
                    "club": team_short_map.get(p_elem.get("team"), ""),
                    "pos": {1: "GKP", 2: "DEF", 3: "MID", 4: "FWD"}.get(p_elem.get("element_type", 1), ""),
                    "bps": bps_val
                })
        bps_sorted = sorted(bps_list, key=lambda x: x["bps"], reverse=True)
        unique_scores = sorted(list({p["bps"] for p in bps_sorted}), reverse=True)
        bonus_award = {}
        if len(unique_scores) >= 1:
            top_val = unique_scores[0]
            top_count = sum(1 for p in bps_sorted if p["bps"] == top_val)
            for p in bps_sorted:
                if p["bps"] == top_val: bonus_award[p["element"]] = 3
            if top_count == 1 and len(unique_scores) >= 2:
                sec_val = unique_scores[1]
                sec_count = sum(1 for p in bps_sorted if p["bps"] == sec_val)
                for p in bps_sorted:
                    if p["bps"] == sec_val: bonus_award[p["element"]] = 2
                if sec_count == 1 and len(unique_scores) >= 3:
                    third_val = unique_scores[2]
                    for p in bps_sorted:
                        if p["bps"] == third_val: bonus_award[p["element"]] = 1
            elif top_count == 2 and len(unique_scores) >= 2:
                sec_val = unique_scores[1]
                for p in bps_sorted:
                    if p["bps"] == sec_val: bonus_award[p["element"]] = 1

        bps_rows = []
        for rank, p in enumerate(bps_sorted[:12], 1):
            b_pts = bonus_award.get(p["element"], 0)
            bps_rows.append({
                "rank": rank, "player": p["player"], "club": p["club"], "pos": p["pos"], "bps": p["bps"],
                "bonus_html": f"<span style='color:#f59e0b; font-weight:800;'>+{b_pts} pts</span>" if b_pts > 0 else "<span style='color:#64748b;'>-</span>"
            })

        # DefCon Table (Directly from Draft live_elements)
        defcon_map = {}
        if is_started and live_elements:
            for elem_str_id, e_data in live_elements.items():
                if not isinstance(e_data, dict): continue
                try:
                    eid = int(elem_str_id)
                except Exception:
                    continue
                p_elem = element_lookup.get(eid, {})
                if p_elem.get("team") not in (h_id, a_id): continue
                pos_num = p_elem.get("element_type", 1)
                if pos_num == 1: continue
                e_stats = e_data.get("stats", {}) if isinstance(e_data.get("stats"), dict) else {}
                cbi = safe_int(e_stats.get("clearances_blocks_interceptions", 0) or e_stats.get("cbi", 0))
                tackles = safe_int(e_stats.get("tackles", 0))
                recov = safe_int(e_stats.get("recoveries", 0) or e_stats.get("ball_recoveries", 0))
                dc_dir = safe_int(e_stats.get("defensive_contributions", 0) or e_stats.get("defcon", 0) or e_stats.get("cbit", 0))
                calc_val = dc_dir if dc_dir > 0 else (cbi + tackles + recov if pos_num in [3, 4] else cbi + tackles)
                if calc_val > 0:
                    defcon_map[eid] = max(defcon_map.get(eid, 0), calc_val)

        dc_list = []
        for eid, dc_val in defcon_map.items():
            if dc_val <= 0: continue
            p_elem = element_lookup.get(eid, {})
            pos_num = p_elem.get("element_type", 1)
            if pos_num == 1: continue
            target_val = 10 if pos_num == 2 else 12
            dc_list.append({
                "player": p_elem.get("web_name", "Unknown"),
                "club": team_short_map.get(p_elem.get("team"), ""),
                "pos": {2: "DEF", 3: "MID", 4: "FWD"}.get(pos_num, "MID"),
                "dc": dc_val, "target": target_val, "is_hit": dc_val >= target_val
            })
        dc_sorted = sorted(dc_list, key=lambda x: (x["dc"], x["is_hit"]), reverse=True)
        dc_rows = []
        for rank, p in enumerate(dc_sorted, 1):
            dc_rows.append({
                "rank": rank, "player": p["player"], "club": p["club"], "pos": p["pos"],
                "defcon_str": f"{p['dc']} / {p['target']}",
                "status_html": "<span style='color:#22c55e; font-weight:800;'>+2 pts ✅</span>" if p["is_hit"] else f"<span style='color:#94a3b8;'>{p['target'] - p['dc']} away</span>"
            })

        lineup_sheet = fetch_epl_match_lineup(f, h_short, a_short, live_elements, element_lookup, selected_gw)

        return {
            "id": f.get("id"),
            "h_name": h_name, "a_name": a_name, "h_short": h_short, "a_short": a_short,
            "is_started": is_started, "is_finished": is_finished,
            "h_score": h_score, "a_score": a_score,
            "status_text": status_text, "status_color": status_color,
            "events": {"h": build_side_events("h", h_id, a_score), "a": build_side_events("a", a_id, h_score)},
            "lineups": lineup_sheet,
            "bps": bps_rows,
            "defcon": dc_rows
        }

    with ThreadPoolExecutor(max_workers=10) as ex:
        fix_results = list(ex.map(process_epl_fixture, fixtures))

    return {
        "gw": selected_gw,
        "detected_gw": detected_gw,
        "all_gws": all_gws,
        "fixtures": fix_results
    }

_PRED_LINEUPS_MEM_CACHE = {"ts": 0.0, "gw": 0, "clubs": {}, "source": ""}

def _norm_pred_str(s):
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFD", str(s).lower()) if unicodedata.category(c) != "Mn")

def _scrape_external_predicted_xis(static_data, force=False):
    global _PRED_LINEUPS_MEM_CACHE
    now = time.time()
    if not force and _PRED_LINEUPS_MEM_CACHE["clubs"] and (now - _PRED_LINEUPS_MEM_CACHE["ts"] < 7200):
        return _PRED_LINEUPS_MEM_CACHE["clubs"], _PRED_LINEUPS_MEM_CACHE["source"]

    if not force and not _PRED_LINEUPS_MEM_CACHE["clubs"]:
        saved = upstash_get_json("cdp_pred_lineups_v1", None)
        if isinstance(saved, dict) and saved.get("clubs") and (now - float(saved.get("ts", 0)) < 7200):
            clubs_int = {int(k): v for k, v in saved["clubs"].items() if str(k).isdigit()}
            if clubs_int:
                _PRED_LINEUPS_MEM_CACHE = {
                    "ts": float(saved.get("ts", now)),
                    "gw": safe_int(saved.get("gw", 0)),
                    "clubs": clubs_int,
                    "source": str(saved.get("source", "RotoWire & FF Scout"))
                }
                return clubs_int, _PRED_LINEUPS_MEM_CACHE["source"]

    elements = (static_data or {}).get("elements", [])
    teams = (static_data or {}).get("teams", [])
    if not elements or not teams:
        return {}, "Scout Model"

    short_to_tid = {str(t.get("short_name", "")).upper(): t.get("id") for t in teams}
    club_rosters = {}
    for el in elements:
        tid = el.get("team")
        if tid:
            club_rosters.setdefault(tid, []).append(el)

    def match_players_in_html_chunk(html_chunk, tid):
        roster = club_rosters.get(tid, [])
        if not roster or not html_chunk:
            return []
        titles = re.findall(r'title="([^"]{3,40})"', html_chunk)
        clean_text = re.sub(r"<[^>]+>", " | ", html_chunk)
        combined_tokens = titles + [t.strip() for t in clean_text.split("|") if 2 <= len(t.strip()) <= 35]

        matched_ids = []
        seen_ids = set()
        for raw_tok in combined_tokens:
            tok_clean = re.sub(r"[^a-z0-9\s\-']", "", _norm_pred_str(raw_tok)).strip()
            if not tok_clean or tok_clean in ("gkp", "gk", "def", "mid", "fwd", "sub", "subs", "injured", "doubtful", "out", "expected", "lineup", "confirmed", "predicted"):
                continue
            tok_words = [w for w in re.split(r"[^a-z0-9]+", tok_clean) if w]
            if not tok_words:
                continue
            tok_last = tok_words[-1]
            best_el = None
            best_score = 0
            for el in roster:
                eid = el.get("id")
                if eid in seen_ids:
                    continue
                wn = _norm_pred_str(el.get("web_name", ""))
                fn1 = _norm_pred_str(el.get("first_name", ""))
                fn2 = _norm_pred_str(el.get("second_name", ""))
                full_n = f"{fn1} {fn2}".strip()

                score = 0
                if tok_clean == full_n or (wn and tok_clean == wn):
                    score = 100
                elif fn2 and tok_clean == fn2 and len(fn2) >= 3:
                    score = 95
                elif wn and tok_last == wn and len(wn) >= 3:
                    score = 90 if len(tok_words) == 1 else 86
                elif fn2 and tok_last == fn2 and len(fn2) >= 4:
                    score = 84
                elif wn and len(wn) >= 4 and wn in tok_words:
                    score = 78

                if score > best_score:
                    best_score = score
                    best_el = el

            if best_el and best_score >= 76:
                seen_ids.add(best_el["id"])
                matched_ids.append(best_el["id"])
                if len(matched_ids) >= 11:
                    break
        return matched_ids

    scraped_clubs = {}
    sources_found = []

    # 1. Scrape RotoWire Premier League Lineups
    try:
        rw_headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"
        }
        r = requests.get("https://www.rotowire.com/soccer/lineups.php", headers=rw_headers, timeout=4.0)
        if r.status_code == 200 and len(r.text) > 4000:
            cards = re.split(r'class="lineup\s+is-soccer', r.text)
            for card in cards[1:]:
                header_part = card[:1800]
                card_tids = []
                for code, kw in CLUB_SEARCH_KEYWORDS.items():
                    tid = short_to_tid.get(code)
                    if not tid:
                        continue
                    m_pos = re.search(rf'(?:>\s*{re.escape(code)}\s*<|{re.escape(kw)})', header_part, re.IGNORECASE)
                    if m_pos:
                        card_tids.append((m_pos.start(), tid))
                card_tids = sorted(card_tids, key=lambda x: x[0])
                unique_card_tids = []
                for _, t_val in card_tids:
                    if t_val not in unique_card_tids:
                        unique_card_tids.append(t_val)

                ul_parts = re.split(r'class="lineup__list\s+is-(?:visit|home)"', card)
                if len(unique_card_tids) >= 2 and len(ul_parts) >= 3:
                    for idx_side in (0, 1):
                        c_tid = unique_card_tids[idx_side]
                        raw_ul = ul_parts[idx_side + 1].split("</ul>")[0]
                        xi_chunk = re.split(r'lineup__title|Injuries', raw_ul, flags=re.IGNORECASE)[0]
                        ids = match_players_in_html_chunk(xi_chunk, c_tid)
                        if len(ids) >= 8:
                            scraped_clubs[c_tid] = ids[:11]
            if scraped_clubs:
                sources_found.append("RotoWire")
    except Exception:
        pass

    # 2. Scrape Fantasy Football Scout Team News for any remaining clubs
    if len(scraped_clubs) < 20:
        try:
            ffs_headers = {
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
                "Accept": "text/html,application/xhtml+xml"
            }
            r2 = requests.get("https://www.fantasyfootballscout.co.uk/team-news/", headers=ffs_headers, timeout=4.0)
            if r2.status_code == 200 and len(r2.text) > 4000:
                html2 = r2.text
                ffs_hit = False
                for code, kw in CLUB_SEARCH_KEYWORDS.items():
                    tid = short_to_tid.get(code)
                    if not tid or tid in scraped_clubs:
                        continue
                    pattern2 = re.compile(rf'{re.escape(kw)}[\s\S]{{0,2600}}?(?:</ul>|</ol>|Next best)', re.IGNORECASE)
                    m2 = pattern2.search(html2)
                    if m2:
                        ids2 = match_players_in_html_chunk(m2.group(0), tid)
                        if len(ids2) >= 8:
                            scraped_clubs[tid] = ids2[:11]
                            ffs_hit = True
                if ffs_hit:
                    sources_found.append("Fantasy Football Scout")
        except Exception:
            pass

    src_label = " & ".join(sources_found) if sources_found else "FPL Press Conference & Form Model"
    if scraped_clubs:
        _PRED_LINEUPS_MEM_CACHE = {"ts": now, "gw": 0, "clubs": scraped_clubs, "source": src_label}
        upstash_set_json("cdp_pred_lineups_v1", {
            "ts": now,
            "clubs": {str(k): v for k, v in scraped_clubs.items()},
            "source": src_label
        })
    return scraped_clubs, src_label

@app.get("/api/epl_predicted_lineups")
def get_epl_predicted_lineups(league_id: int = 63, alias: str = "", force: int = 0):
    clean_alias = str(alias).strip()
    if clean_alias.lower() == "admin":
        clean_alias = "Andy"
    user_lid = MANAGER_LEAGUES.get(clean_alias, safe_int(league_id) or 63)
    div_short = LEAGUE_ID_TO_KEY.get(user_lid, "CDP").split(" ")[0]

    static_data = cached_fpl_static() or {}
    all_fixtures = cached_all_fixtures() or []
    league_details, element_status = cached_league_data(user_lid)
    detected_gw, _ = detect_current_gw(league_details)

    # Lock strictly to the upcoming unstarted fixtures
    cur_gw_fixes = [f for f in all_fixtures if safe_int(f.get("event")) == detected_gw]
    unstarted_cur = [
        f for f in cur_gw_fixes
        if not f.get("started", False) and not f.get("finished", False) and not f.get("finished_provisional", False)
    ]
    if unstarted_cur:
        target_gw = detected_gw
        upcoming_fixtures = unstarted_cur
    else:
        target_gw = min(38, detected_gw + 1)
        upcoming_fixtures = [
            f for f in all_fixtures
            if safe_int(f.get("event")) == target_gw
            and not f.get("started", False) and not f.get("finished", False)
        ]

    upcoming_fixtures = sorted(
        upcoming_fixtures,
        key=lambda x: (str(x.get("kickoff_time") or "9999"), safe_int(x.get("id")))
    )

    pos_map = {item["id"]: item["singular_name_short"] for item in static_data.get("element_types", [])}
    team_name_map = {item["id"]: item["name"] for item in static_data.get("teams", [])}
    team_short_map = {item["id"]: item["short_name"] for item in static_data.get("teams", [])}

    entry_alias_map = {}
    for e in (league_details or {}).get("league_entries", []):
        if e.get("entry_id"):
            entry_alias_map[safe_int(e["entry_id"])] = engine.get_manager_alias(
                e.get("player_first_name", ""), e.get("player_last_name", "")
            )
    owner_map = {
        safe_int(item["element"]): safe_int(item.get("owner"))
        for item in (element_status or {}).get("element_status", [])
        if item.get("owner")
    }

    prev_gw = max(1, target_gw - 1)
    prev_live = cached_live_event(prev_gw) or {}
    prev_elems = prev_live.get("elements", {}) if isinstance(prev_live, dict) else {}

    scraped_clubs, scrape_source = _scrape_external_predicted_xis(static_data, force=(force == 1))

    club_players_map = {}
    for raw_elem in static_data.get("elements", []):
        tid = raw_elem.get("team")
        if not tid:
            continue
        eid = raw_elem["id"]
        pos_str = pos_map.get(raw_elem.get("element_type", 1), "MID")
        avail = get_availability_multiplier(raw_elem)
        form_val = float(raw_elem.get("form") or 0.0)
        ppg_val = float(raw_elem.get("points_per_game") or 0.0)
        ict_val = float(raw_elem.get("ict_index") or 0.0)
        tot_pts = safe_int(raw_elem.get("total_points", 0))
        mins_season = safe_int(raw_elem.get("minutes", 0))
        prev_st = (prev_elems.get(str(eid)) or prev_elems.get(eid) or {}).get("stats", {})
        prev_mins = safe_int(prev_st.get("minutes", 0))

        if avail <= 0.0:
            rank_score = -999.0
        else:
            prev_start_bonus = 18.0 if prev_mins >= 60 else (6.0 if prev_mins > 0 else 0.0)
            mins_bonus = min(12.0, mins_season / 65.0)
            rank_score = (prev_start_bonus + mins_bonus + (ppg_val * 2.2) + (form_val * 1.8) + (ict_val * 0.04)) * avail

        owner_eid = owner_map.get(eid)
        owner_alias = entry_alias_map.get(owner_eid, "") if owner_eid else ""
        if not owner_alias:
            owner_pill = "🟢 Free Agent"
            owner_html = "<span style='color:#22c55e; font-weight:800;'>🟢 Free Agent</span>"
        elif clean_alias and owner_alias.lower() == clean_alias.lower():
            owner_pill = f"⭐ {owner_alias}"
            owner_html = f"<span style='color:#f59e0b; font-weight:800;'>⭐ {owner_alias} (You)</span>"
        else:
            owner_pill = f"👤 {owner_alias}"
            owner_html = f"<span style='color:#38bdf8; font-weight:700;'>👤 {owner_alias}</span>"

        club_players_map.setdefault(tid, []).append({
            "id": eid,
            "Player": str(raw_elem.get("web_name", "Unknown")),
            "Pos": pos_str,
            "pos_rank": POS_ORDER.get(pos_str, 99),
            "Club": str(team_short_map.get(tid, "PL")).upper(),
            "Opp": "",
            "owner_pill": owner_pill,
            "owner_html": owner_html,
            "Pts": tot_pts,
            "Proj": 0.0,
            "Mins": mins_season,
            "G": safe_int(raw_elem.get("goals_scored", 0)),
            "A": safe_int(raw_elem.get("assists", 0)),
            "CS": safe_int(raw_elem.get("clean_sheets", 0)),
            "GC": safe_int(raw_elem.get("goals_conceded", 0)),
            "Bonus": safe_int(raw_elem.get("bonus", 0)),
            "Saves": safe_int(raw_elem.get("saves", 0)),
            "YC": safe_int(raw_elem.get("yellow_cards", 0)),
            "RC": safe_int(raw_elem.get("red_cards", 0)),
            "Penalties_Saved": safe_int(raw_elem.get("penalties_saved", 0)),
            "Penalties_Missed": safe_int(raw_elem.get("penalties_missed", 0)),
            "DEFCON_Achieved": False,
            "State": "YTP",
            "sub_action": "",
            "status": str(raw_elem.get("status", "a")).lower(),
            "health_label": get_health_label(raw_elem),
            "avail": avail,
            "chance_of_playing_next_round": raw_elem.get("chance_of_playing_next_round"),
            "rank_score": rank_score
        })

    def build_club_predicted_sheet(tid):
        roster = sorted(club_players_map.get(tid, []), key=lambda x: x["rank_score"], reverse=True)
        by_id = {p["id"]: p for p in roster}
        scraped_ids = scraped_clubs.get(tid, [])

        seed_players = [by_id[pid] for pid in scraped_ids if pid in by_id and by_id[pid]["avail"] > 0]
        used_ids = {p["id"] for p in seed_players}

        gks = [p for p in seed_players if p["Pos"] == "GKP"][:1]
        defs = [p for p in seed_players if p["Pos"] == "DEF"][:5]
        mids = [p for p in seed_players if p["Pos"] == "MID"][:5]
        fwds = [p for p in seed_players if p["Pos"] == "FWD"][:3]

        rem_pool = [p for p in roster if p["id"] not in used_ids and p["avail"] > 0]
        if not gks:
            gk_cand = next((p for p in rem_pool if p["Pos"] == "GKP"), None)
            if gk_cand:
                gks.append(gk_cand)
                used_ids.add(gk_cand["id"])
                rem_pool = [p for p in rem_pool if p["id"] != gk_cand["id"]]

        while len(defs) < 3:
            d_cand = next((p for p in rem_pool if p["Pos"] == "DEF"), None)
            if not d_cand: break
            defs.append(d_cand); used_ids.add(d_cand["id"])
            rem_pool = [p for p in rem_pool if p["id"] != d_cand["id"]]

        while len(mids) < 2:
            m_cand = next((p for p in rem_pool if p["Pos"] == "MID"), None)
            if not m_cand: break
            mids.append(m_cand); used_ids.add(m_cand["id"])
            rem_pool = [p for p in rem_pool if p["id"] != m_cand["id"]]

        while len(fwds) < 1:
            f_cand = next((p for p in rem_pool if p["Pos"] == "FWD"), None)
            if not f_cand: break
            fwds.append(f_cand); used_ids.add(f_cand["id"])
            rem_pool = [p for p in rem_pool if p["id"] != f_cand["id"]]

        current_xi = gks + defs + mids + fwds
        for p in rem_pool:
            if len(current_xi) >= 11:
                break
            if p["Pos"] == "DEF" and len(defs) < 5:
                defs.append(p); current_xi.append(p); used_ids.add(p["id"])
            elif p["Pos"] == "MID" and len(mids) < 5:
                mids.append(p); current_xi.append(p); used_ids.add(p["id"])
            elif p["Pos"] == "FWD" and len(fwds) < 3:
                fwds.append(p); current_xi.append(p); used_ids.add(p["id"])

        xi_sorted = sorted(current_xi, key=lambda x: (x["pos_rank"], -x["rank_score"]))
        formation_str = f"{len(defs)}-{len(mids)}-{len(fwds)}"

        # Starting XI only (no bench), with division ownership displayed directly on the pitch pill
        pitch_payload = make_pitch_payload(xi_sorted, [], show_proj_pill=False)
        owner_by_name = {p["Player"]: p["owner_pill"] for p in xi_sorted}
        for row in pitch_payload.get("pitch", []):
            for token in row:
                token["fixture"] = ""
                token["pill_text"] = owner_by_name.get(token["name"], "🟢 Free Agent")
                token["events"] = ""

        starters_table = [{
            "name": p["Player"],
            "pos": p["Pos"],
            "status": p["health_label"],
            "owner_html": p["owner_html"]
        } for p in xi_sorted]

        return {
            "formation": formation_str,
            "pitch": pitch_payload,
            "starters": starters_table
        }

    fixtures_out = []
    for f in upcoming_fixtures:
        h_id, a_id = f.get("team_h"), f.get("team_a")
        h_name = team_name_map.get(h_id, "Home")
        a_name = team_name_map.get(a_id, "Away")
        h_short = team_short_map.get(h_id, "H")
        a_short = team_short_map.get(a_id, "A")
        ko = f.get("kickoff_time")
        try:
            ko_text = pd.to_datetime(ko).strftime("%a %d %b, %H:%M") if ko else f"GW {target_gw}"
        except Exception:
            ko_text = f"GW {target_gw}"

        h_sheet = build_club_predicted_sheet(h_id)
        a_sheet = build_club_predicted_sheet(a_id)

        fixtures_out.append({
            "id": f.get("id"),
            "gw": target_gw,
            "h_name": h_name, "a_name": a_name,
            "h_short": h_short, "a_short": a_short,
            "ko_text": ko_text,
            "h_formation": h_sheet["formation"],
            "a_formation": a_sheet["formation"],
            "pitch_h": h_sheet["pitch"],
            "pitch_a": a_sheet["pitch"],
            "h_starters": h_sheet["starters"],
            "a_starters": a_sheet["starters"]
        })

    return {
        "gw": target_gw,
        "div": div_short,
        "source": scrape_source,
        "fixtures": fixtures_out
    }

# ==========================================
# 4. STANDINGS
# ==========================================
_OPT_SCORE_HIST_CACHE = None

@app.get("/api/standings")
def get_standings(league_id: int = 63):
    global _OPT_SCORE_HIST_CACHE
    static_data = cached_fpl_static()
    league_details, _ = cached_league_data(league_id)
    all_fixtures = cached_all_fixtures()

    current_gw, _ = detect_current_gw(league_details)
    last_completed_gw = current_gw - 1 if current_gw > 1 else 1

    gw_started = True
    events_list = static_data.get("events", []) if static_data else []
    if isinstance(events_list, dict):
        events_list = events_list.get("data", [])
    target_ev = next((ev for ev in events_list if ev.get("id") == current_gw), None)
    if target_ev and target_ev.get("deadline_time"):
        try:
            deadline_dt = datetime.fromisoformat(target_ev["deadline_time"].replace("Z", "+00:00"))
            if datetime.now(timezone.utc) < deadline_dt:
                gw_started = False
        except Exception:
            pass

    entries = league_details.get("league_entries", []) if league_details else []
    matches = league_details.get("matches", []) if league_details else []
    lentry_map = {e["id"]: e for e in entries}

    pos_map = {item["id"]: item["singular_name_short"] for item in static_data["element_types"]}
    team_map = {item["id"]: item["short_name"] for item in static_data["teams"]}
    element_lookup = {item["id"]: item for item in static_data["elements"]}

    live_data = cached_live_event(current_gw)
    live_elements = live_data.get("elements", {}) if live_data else {}
    club_minutes = {}
    for elem_str_id, e_info in live_elements.items():
        try:
            c_id = element_lookup.get(int(elem_str_id), {}).get("team")
            if c_id:
                club_minutes[c_id] = club_minutes.get(c_id, 0) + safe_int(e_info.get("stats", {}).get("minutes", 0))
        except Exception:
            pass

    if _OPT_SCORE_HIST_CACHE is None:
        loaded_opt = upstash_get_json("cdp_opt_scores_v1", {})
        _OPT_SCORE_HIST_CACHE = loaded_opt if isinstance(loaded_opt, dict) else {}

    sorted_matches = sorted(matches, key=lambda x: x.get("event", 0))

    comp_matches = [
        m for m in sorted_matches
        if m.get("event", 0) < current_gw and m.get("finished", False)
        and m.get("league_entry_1") in lentry_map and m.get("league_entry_2") in lentry_map
    ]

    missing_opt_pairs = []
    for m in comp_matches:
        ev = safe_int(m.get("event", 0))
        for tid_key, pts_key in [("league_entry_1", "league_entry_1_points"), ("league_entry_2", "league_entry_2_points")]:
            tid = m.get(tid_key)
            eid = lentry_map.get(tid, {}).get("entry_id")
            if eid and f"{eid}_{ev}" not in _OPT_SCORE_HIST_CACHE:
                missing_opt_pairs.append((eid, ev, safe_int(m.get(pts_key, 0))))

    if missing_opt_pairs:
        needed_gws = sorted(list({ev for (_, ev, _) in missing_opt_pairs}))
        with ThreadPoolExecutor(max_workers=8) as g_ex:
            gw_live_list = list(g_ex.map(lambda g: (g, cached_live_event(g) or {}), needed_gws))
        gw_live_map = {g: (ld.get("elements", {}) if isinstance(ld, dict) else {}) for g, ld in gw_live_list}

        unique_eid_ev = list({(eid, ev) for (eid, ev, _) in missing_opt_pairs})
        with ThreadPoolExecutor(max_workers=10) as p_ex:
            list(p_ex.map(lambda pair: cached_entry_event(pair[0], pair[1]), unique_eid_ev))

        opt_dirty = False
        for eid, ev, act_s in missing_opt_pairs:
            c_key = f"{eid}_{ev}"
            if c_key in _OPT_SCORE_HIST_CACHE:
                continue
            picks = cached_entry_event(eid, ev)
            l_elems = gw_live_map.get(ev, {})
            if not picks or not picks.get("picks") or not l_elems:
                _OPT_SCORE_HIST_CACHE[c_key] = act_s
                continue
            gk_pts, def_pts, mid_pts, fwd_pts = [], [], [], []
            for p in picks.get("picks", []):
                el_id = p["element"]
                raw_elem = element_lookup.get(el_id, {})
                p_str = pos_map.get(raw_elem.get("element_type", 1), "MID")
                e_data = l_elems.get(str(el_id)) or l_elems.get(el_id) or {}
                pts_val = safe_int((e_data.get("stats", {}) if isinstance(e_data, dict) else {}).get("total_points", 0))
                if p_str == "GKP": gk_pts.append(pts_val)
                elif p_str == "DEF": def_pts.append(pts_val)
                elif p_str == "MID": mid_pts.append(pts_val)
                elif p_str == "FWD": fwd_pts.append(pts_val)
            gk_pts.sort(reverse=True)
            def_pts.sort(reverse=True)
            mid_pts.sort(reverse=True)
            fwd_pts.sort(reverse=True)
            best_gk = gk_pts[0] if gk_pts else 0
            opt_val = act_s
            for d_cnt in range(3, len(def_pts) + 1):
                for m_cnt in range(2, len(mid_pts) + 1):
                    f_cnt = 10 - d_cnt - m_cnt
                    if 1 <= f_cnt <= len(fwd_pts):
                        cand = best_gk + sum(def_pts[:d_cnt]) + sum(mid_pts[:m_cnt]) + sum(fwd_pts[:f_cnt])
                        if cand > opt_val:
                            opt_val = cand
            _OPT_SCORE_HIST_CACHE[c_key] = opt_val
            opt_dirty = True

        if opt_dirty:
            upstash_set_json("cdp_opt_scores_v1", _OPT_SCORE_HIST_CACHE)

    if gw_started:
        active_eids = [e.get("entry_id") for e in entries if e.get("entry_id")]
        if active_eids:
            with ThreadPoolExecutor(max_workers=8) as p_ex:
                list(p_ex.map(lambda eid: cached_entry_event(eid, current_gw), active_eids))

    prev_off_stats = {e["id"]: {"pf": 0, "pts": 0} for e in entries}
    official_stats = {e["id"]: {"wins": 0, "draws": 0, "losses": 0, "pf": 0, "pts": 0} for e in entries}
    live_stats = {e["id"]: {"wins": 0, "draws": 0, "losses": 0, "pf": 0, "pts": 0} for e in entries}
    optimum_stats = {e["id"]: {"wins": 0, "draws": 0, "losses": 0, "pf": 0, "pts": 0} for e in entries}

    off_res = {e["id"]: [] for e in entries}
    liv_res = {e["id"]: [] for e in entries}
    opt_res = {e["id"]: [] for e in entries}

    for m in sorted_matches:
        ev = m["event"]
        t1_id, t2_id = m["league_entry_1"], m["league_entry_2"]
        if t1_id not in official_stats or t2_id not in official_stats:
            continue
        if ev < current_gw and m.get("finished", False):
            s1, s2 = safe_int(m.get("league_entry_1_points", 0)), safe_int(m.get("league_entry_2_points", 0))
            for st_map, res_map in [(official_stats, off_res), (live_stats, liv_res)]:
                st_map[t1_id]["pf"] += s1
                st_map[t2_id]["pf"] += s2
                if s1 > s2:
                    st_map[t1_id]["wins"] += 1; st_map[t1_id]["pts"] += 3; st_map[t2_id]["losses"] += 1
                    res_map[t1_id].append("W"); res_map[t2_id].append("L")
                elif s2 > s1:
                    st_map[t2_id]["wins"] += 1; st_map[t2_id]["pts"] += 3; st_map[t1_id]["losses"] += 1
                    res_map[t2_id].append("W"); res_map[t1_id].append("L")
                else:
                    st_map[t1_id]["draws"] += 1; st_map[t1_id]["pts"] += 1
                    st_map[t2_id]["draws"] += 1; st_map[t2_id]["pts"] += 1
                    res_map[t1_id].append("D"); res_map[t2_id].append("D")

            eid1 = lentry_map.get(t1_id, {}).get("entry_id")
            eid2 = lentry_map.get(t2_id, {}).get("entry_id")
            opt1 = safe_int(_OPT_SCORE_HIST_CACHE.get(f"{eid1}_{ev}", s1))
            opt2 = safe_int(_OPT_SCORE_HIST_CACHE.get(f"{eid2}_{ev}", s2))
            optimum_stats[t1_id]["pf"] += opt1
            optimum_stats[t2_id]["pf"] += opt2
            if opt1 > opt2:
                optimum_stats[t1_id]["wins"] += 1; optimum_stats[t1_id]["pts"] += 3; optimum_stats[t2_id]["losses"] += 1
                opt_res[t1_id].append("W"); opt_res[t2_id].append("L")
            elif opt2 > opt1:
                optimum_stats[t2_id]["wins"] += 1; optimum_stats[t2_id]["pts"] += 3; optimum_stats[t1_id]["losses"] += 1
                opt_res[t2_id].append("W"); opt_res[t1_id].append("L")
            else:
                optimum_stats[t1_id]["draws"] += 1; optimum_stats[t1_id]["pts"] += 1
                optimum_stats[t2_id]["draws"] += 1; optimum_stats[t2_id]["pts"] += 1
                opt_res[t1_id].append("D"); opt_res[t2_id].append("D")

            if ev < last_completed_gw:
                prev_off_stats[t1_id]["pf"] += s1
                prev_off_stats[t2_id]["pf"] += s2
                if s1 > s2:
                    prev_off_stats[t1_id]["pts"] += 3
                elif s2 > s1:
                    prev_off_stats[t2_id]["pts"] += 3
                else:
                    prev_off_stats[t1_id]["pts"] += 1
                    prev_off_stats[t2_id]["pts"] += 1

        elif ev == current_gw:
            if not gw_started:
                continue

            if m.get("finished", False):
                s1, s2 = safe_int(m.get("league_entry_1_points", 0)), safe_int(m.get("league_entry_2_points", 0))
            else:
                p1 = cached_entry_event(lentry_map[t1_id].get("entry_id"), current_gw)
                p2 = cached_entry_event(lentry_map[t2_id].get("entry_id"), current_gw)
                _, _, s1, _, _, _, _, _ = full_evaluate_lineup(p1, live_elements, element_lookup, club_minutes, pos_map, team_map, current_gw, all_fixtures)
                _, _, s2, _, _, _, _, _ = full_evaluate_lineup(p2, live_elements, element_lookup, club_minutes, pos_map, team_map, current_gw, all_fixtures)

            live_stats[t1_id]["pf"] += s1
            live_stats[t2_id]["pf"] += s2
            if s1 > s2:
                live_stats[t1_id]["wins"] += 1; live_stats[t1_id]["pts"] += 3; live_stats[t2_id]["losses"] += 1
                liv_res[t1_id].append("W"); liv_res[t2_id].append("L")
            elif s2 > s1:
                live_stats[t2_id]["wins"] += 1; live_stats[t2_id]["pts"] += 3; live_stats[t1_id]["losses"] += 1
                liv_res[t2_id].append("W"); liv_res[t1_id].append("L")
            else:
                live_stats[t1_id]["draws"] += 1; live_stats[t1_id]["pts"] += 1
                live_stats[t2_id]["draws"] += 1; live_stats[t2_id]["pts"] += 1
                liv_res[t1_id].append("D"); liv_res[t2_id].append("D")

    def get_streak_html(res_list):
        if not res_list: return ""
        last_res = res_list[-1]
        count = 0
        for r in reversed(res_list):
            if r == last_res:
                count += 1
            else:
                break
        color = "#22c55e" if last_res == "W" else ("#ef4444" if last_res == "L" else "#94a3b8")
        return f" <span style='color:{color}; font-size:0.85em; font-weight:800;'>({count}{last_res})</span>"

    prev_off_rows = [{"team_id": tid, "pf": st["pf"], "pts": st["pts"]} for tid, st in prev_off_stats.items()]
    prev_off_rows = sorted(prev_off_rows, key=lambda x: (x["pts"], x["pf"]), reverse=True)
    prev_off_rank_map = {r["team_id"]: idx for idx, r in enumerate(prev_off_rows, 1)}

    off_rows = []
    for e in entries:
        tid = e["id"]
        st = official_stats[tid]
        alias = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
        alias_with_streak = alias + get_streak_html(off_res[tid])
        off_rows.append({"team_id": tid, "team": e.get("entry_name", "Team"), "manager": alias_with_streak, "w": st["wins"], "d": st["draws"], "l": st["losses"], "pf": st["pf"], "pts": st["pts"]})

    off_rows = sorted(off_rows, key=lambda x: (x["pts"], x["pf"]), reverse=True)
    off_rank_map = {}
    for idx, r in enumerate(off_rows, 1):
        r["pos"] = idx
        off_rank_map[r["team_id"]] = idx

        diff = prev_off_rank_map.get(r["team_id"], idx) - idx
        if diff > 0:
            r["move_html"] = f"<span style='color:#22c55e; font-weight:800;'>▲ {diff}</span>"
        elif diff < 0:
            r["move_html"] = f"<span style='color:#ef4444; font-weight:800;'>▼ {abs(diff)}</span>"
        else:
            r["move_html"] = "<span style='color:#64748b; font-weight:700;'>▬</span>"

    live_rows = []
    for e in entries:
        tid = e["id"]
        st = live_stats[tid]
        alias = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
        alias_with_streak = alias + get_streak_html(liv_res[tid])
        live_rows.append({"team_id": tid, "team": e.get("entry_name", "Team"), "manager": alias_with_streak, "w": st["wins"], "d": st["draws"], "l": st["losses"], "pf": st["pf"], "pts": st["pts"]})

    live_rows = sorted(live_rows, key=lambda x: (x["pts"], x["pf"]), reverse=True)
    for idx, r in enumerate(live_rows, 1):
        r["pos"] = idx
        diff = off_rank_map.get(r["team_id"], idx) - idx
        if diff > 0:
            r["move_html"] = f"<span style='color:#22c55e; font-weight:800;'>▲ {diff}</span>"
        elif diff < 0:
            r["move_html"] = f"<span style='color:#ef4444; font-weight:800;'>▼ {abs(diff)}</span>"
        else:
            r["move_html"] = "<span style='color:#64748b; font-weight:700;'>▬</span>"

    opt_rows = []
    for e in entries:
        tid = e["id"]
        st = optimum_stats[tid]
        off_st = official_stats[tid]
        pf_diff = st["pf"] - off_st["pf"]
        pts_diff = st["pts"] - off_st["pts"]
        alias = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
        alias_with_streak = alias + get_streak_html(opt_res[tid])
        opt_rows.append({
            "team_id": tid,
            "team": e.get("entry_name", "Team"),
            "manager": alias_with_streak,
            "w": st["wins"],
            "d": st["draws"],
            "l": st["losses"],
            "pf": st["pf"],
            "pf_diff": pf_diff,
            "pts": st["pts"],
            "pts_diff": pts_diff
        })

    opt_rows = sorted(opt_rows, key=lambda x: (x["pts"], x["pf"]), reverse=True)
    for idx, r in enumerate(opt_rows, 1):
        r["pos"] = idx
        diff = off_rank_map.get(r["team_id"], idx) - idx
        if diff > 0:
            r["move_html"] = f"<span style='color:#22c55e; font-weight:800;'>▲ {diff}</span>"
        elif diff < 0:
            r["move_html"] = f"<span style='color:#ef4444; font-weight:800;'>▼ {abs(diff)}</span>"
        else:
            r["move_html"] = "<span style='color:#64748b; font-weight:700;'>▬</span>"

    return {
        "league_id": league_id,
        "current_gw": current_gw,
        "last_completed_gw": last_completed_gw,
        "live_table": live_rows,
        "official_table": off_rows,
        "optimum_table": opt_rows
    }

# ==========================================
# 5. SQUAD ANALYSER (STRICTLY LOCKED TO USER)
# ==========================================
@app.get("/api/squad_analyser")
def get_squad_analyser(league_id: int = 63, alias: str = "", target_gw: str = "0", focus: str = "Squad Needs (Auto)"):
    clean_alias = alias.strip()
    user_league_id = MANAGER_LEAGUES.get(clean_alias, league_id)

    static_data = cached_fpl_static()
    league_details, element_status = cached_league_data(user_league_id)
    all_fixtures = cached_all_fixtures()

    current_gw, all_events = detect_current_gw(league_details)
    future_gws = [g for g in all_events if g >= current_gw] or [current_gw]
    try:
        t_gw = int(target_gw) if int(target_gw) in future_gws else current_gw
    except Exception:
        t_gw = current_gw

    entries = league_details.get("league_entries", []) if league_details else []
    matched_entry_id = None
    entry_label_map = {}
    for e in entries:
        eid = e.get("entry_id")
        m_alias = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
        lbl = f"{m_alias} ({e.get('entry_name', 'Team')})"
        entry_label_map[eid] = lbl
        if m_alias.lower() == clean_alias.lower():
            matched_entry_id = eid

    if not matched_entry_id:
        return {
            "locked": True,
            "lock_message": "🔒 Squad Analyser Locked: Could not match your login alias to an active squad."
        }
    sel_entry_id = matched_entry_id

    pos_map = {item["id"]: item["singular_name_short"] for item in static_data["element_types"]}
    team_map = {item["id"]: item["short_name"] for item in static_data["teams"]}
    team_full_map = {item["id"]: item["name"] for item in static_data["teams"]}

    matches = league_details.get("matches", []) if league_details else []
    fin_events = sorted(list({m["event"] for m in matches if m.get("finished", False)}))
    prev1 = cached_live_event(fin_events[-1]) if fin_events else None
    prev2 = cached_live_event(fin_events[-2]) if len(fin_events) >= 2 else None
    last_5_gws, last_5_lookup = _get_last_5_gw_lookup(fin_events)

    def fmt_fdr_opp(f, tid):
        is_home = (f.get("team_h") == tid)
        opp_id = f.get("team_a") if is_home else f.get("team_h")
        opp_lbl = f"{team_map.get(opp_id, 'OPP')} ({'H' if is_home else 'A'})"
        diff = safe_int(f.get("team_h_difficulty", 3) if is_home else f.get("team_a_difficulty", 3))
        color = "#22c55e" if diff <= 2 else ("#f59e0b" if diff == 3 else "#ef4444")
        return f"<span style='color:{color}; font-weight:800;'>{opp_lbl}</span>"

    def get_next_3(tid):
        if not all_fixtures or not tid: return "TBD"
        up = sorted([f for f in all_fixtures if not f.get("finished", False) and (f.get("team_h") == tid or f.get("team_a") == tid)], key=lambda x: (x.get("event") or 99, x.get("kickoff_time") or ""))[:3]
        if not up: return "None"
        return ", ".join([fmt_fdr_opp(f, tid) for f in up])

    def get_single_gw_opp(tid, g_num):
        if not all_fixtures or not tid: return "TBD"
        t_fixes = [f for f in all_fixtures if f.get("event") == g_num and (f.get("team_h") == tid or f.get("team_a") == tid)]
        if not t_fixes: return "Blank"
        return ", ".join([fmt_fdr_opp(f, tid) for f in t_fixes])

    owner_map = {item["element"]: item.get("owner") for item in (element_status or {}).get("element_status", [])}
    all_entry_ids = set(entry_label_map.keys())

    players = []
    for raw_elem in static_data.get("elements", []):
        eid = raw_elem["id"]
        if eid not in owner_map:
            continue
        owner = owner_map[eid]
        tid = raw_elem.get("team")
        pos_str = pos_map.get(raw_elem.get("element_type", 1), "MID")
        form_val = round(float(raw_elem.get("form") or 0.0), 1)
        ppg_val = round(float(raw_elem.get("points_per_game") or 0.0), 1)
        ict_val = round(float(raw_elem.get("ict_index") or 0.0), 1)
        tot_pts = safe_int(raw_elem.get("total_points", 0))
        mins = safe_int(raw_elem.get("minutes", 0))
        avail = round(get_availability_multiplier(raw_elem), 1)

        s_id = str(eid)
        l2_pts = 0
        if prev1: l2_pts += safe_int(prev1.get("elements", {}).get(s_id, {}).get("stats", {}).get("total_points", 0))
        if prev2: l2_pts += safe_int(prev2.get("elements", {}).get(s_id, {}).get("stats", {}).get("total_points", 0))

        if avail <= 0.0:
            proj_gw = 0.0
            starter_rating = -9999.0
        else:
            base_exp = ((ppg_val * 0.6) + (form_val * 0.4)) * avail
            if t_gw > 3 and (mins / max(1.0, float(t_gw * 60))) < 0.6:
                base_exp *= 0.8
            if base_exp <= 0:
                base_exp = 2.0
            proj_gw = round(base_exp * get_fdr_multiplier(tid, t_gw, all_fixtures), 1)
            starter_rating = round(((form_val * 1.8) + (ppg_val * 2.0) + (ict_val * 0.05)) * avail, 1)

        full_n = f"{raw_elem.get('first_name', '')} {raw_elem.get('second_name', '')}".strip() or str(raw_elem.get("web_name", "Unknown"))
        club_short = str(team_map.get(tid, "PL")).upper()
        owner_lbl = entry_label_map.get(owner, "Free Agent").split(" (")[0] if owner else "Free Agent"

        players.append({
            "id": eid, "web_name": str(raw_elem.get("web_name", "Unknown")),
            "full_name": full_n,
            "position": pos_str, "pos_rank": POS_ORDER.get(pos_str, 99),
            "club": club_short, "club_full": str(team_full_map.get(tid, club_short)), "team": tid,
            "owner": owner, "owner_label": owner_lbl,
            "form": form_val, "ppg": ppg_val, "ict": ict_val,
            "total_points": tot_pts, "minutes": mins, "avail_factor": avail,
            "g": safe_int(raw_elem.get("goals_scored", 0)),
            "a": safe_int(raw_elem.get("assists", 0)),
            "cs": safe_int(raw_elem.get("clean_sheets", 0)),
            "gc": safe_int(raw_elem.get("goals_conceded", 0)),
            "bonus": safe_int(raw_elem.get("bonus", 0)),
            "saves": safe_int(raw_elem.get("saves", 0)),
            "yc": safe_int(raw_elem.get("yellow_cards", 0)),
            "rc": safe_int(raw_elem.get("red_cards", 0)),
            "p_saved": safe_int(raw_elem.get("penalties_saved", 0)),
            "p_missed": safe_int(raw_elem.get("penalties_missed", 0)),
            "health_status": get_health_label(raw_elem),
            "injury_forecast": build_injury_forecast(raw_elem),
            "status": raw_elem.get("status", "a"),
            "chance_of_playing_next_round": raw_elem.get("chance_of_playing_next_round"),
            "last_2_pts": l2_pts,
            "last_5_str": _format_last_5_pts(eid, last_5_gws, last_5_lookup),
            "next_3": get_next_3(tid),
            "gw_opp": get_single_gw_opp(tid, t_gw),
            "proj_gw": proj_gw, "starter_rating": starter_rating
        })

    my_squad = sorted([p for p in players if p["owner"] == sel_entry_id], key=lambda x: (x["proj_gw"], x["starter_rating"]), reverse=True)
    waiver_pool = [p for p in players if not p["owner"]]

    gks = [p for p in my_squad if p["position"] == "GKP"]
    defs = [p for p in my_squad if p["position"] == "DEF"]
    mids = [p for p in my_squad if p["position"] == "MID"]
    fwds = [p for p in my_squad if p["position"] == "FWD"]

    starting_xi = []
    bench_gk = []
    if gks:
        starting_xi.append(gks[0])
        bench_gk.extend(gks[1:])
    starting_xi.extend(defs[:3])
    starting_xi.extend(mids[:2])
    starting_xi.extend(fwds[:1])

    used_ids = {p["id"] for p in starting_xi}
    rem_outfield = [p for p in my_squad if p["id"] not in used_ids and p["position"] != "GKP"]
    starting_xi.extend(rem_outfield[:(11 - len(starting_xi))])

    final_xi_ids = {p["id"] for p in starting_xi}
    bench_outfield = sorted([p for p in my_squad if p["id"] not in final_xi_ids and p["position"] != "GKP"], key=lambda x: (x["pos_rank"], -x["proj_gw"]))

    starting_xi_sorted = sorted(starting_xi, key=lambda x: (x["pos_rank"], -x["proj_gw"]))
    xi_proj_sum = f"{sum(p['proj_gw'] for p in starting_xi_sorted):.1f}"

    def to_pitch_rec(p):
        return {
            "Player": p["web_name"], "full_name": p["full_name"],
            "Pos": p["position"], "Club": p["club"], "club_full": p["club_full"],
            "Opp": p["gw_opp"], "Pts": p["total_points"], "Proj": p["proj_gw"],
            "Mins": p["minutes"], "G": p["g"], "A": p["a"],
            "CS": p["cs"], "GC": p["gc"], "Bonus": p["bonus"], "Saves": p["saves"],
            "YC": p["yc"], "RC": p["rc"],
            "Penalties_Saved": p["p_saved"], "Penalties_Missed": p["p_missed"],
            "DEFCON_Achieved": False, "State": "YTP", "sub_action": "",
            "status": p["status"], "chance_of_playing_next_round": p["chance_of_playing_next_round"],
            "is_season_card": True,
            "injury_forecast": p["injury_forecast"],
            "last_5_str": p["last_5_str"],
            "next_3": p["next_3"],
            "owner_label": p["owner_label"],
            "form": f"{p['form']:.1f}",
            "ppg": f"{p['ppg']:.1f}"
        }

    pitch_data = make_pitch_payload(
        [to_pitch_rec(p) for p in starting_xi_sorted],
        [to_pitch_rec(p) for p in (bench_gk + bench_outfield)],
        show_proj_pill=True
    )

    xi_table = [{
        "player": p["web_name"], "pos": p["position"], "club": p["club"], "status": p["health_status"],
        "gw_proj": f"{p['proj_gw']:.1f}", "season_pts": p["total_points"], "last_2": p["last_2_pts"],
        "next_3": p["next_3"], "ppg": f"{p['ppg']:.1f}", "form": f"{p['form']:.1f}"
    } for p in starting_xi_sorted]

    bench_table = []
    for bg in bench_gk:
        bench_table.append({
            "role": "GK Sub", "player": bg["web_name"], "pos": bg["position"], "club": bg["club"], "status": bg["health_status"],
            "gw_proj": f"{bg['proj_gw']:.1f}", "season_pts": bg["total_points"], "last_2": bg["last_2_pts"],
            "next_3": bg["next_3"], "ppg": f"{bg['ppg']:.1f}", "form": f"{bg['form']:.1f}"
        })
    for idx, bo in enumerate(bench_outfield, 1):
        bench_table.append({
            "role": f"Sub {idx}", "player": bo["web_name"], "pos": bo["position"], "club": bo["club"], "status": bo["health_status"],
            "gw_proj": f"{bo['proj_gw']:.1f}", "season_pts": bo["total_points"], "last_2": bo["last_2_pts"],
            "next_3": bo["next_3"], "ppg": f"{bg['ppg']:.1f}" if False else f"{bo['ppg']:.1f}", "form": f"{bo['form']:.1f}"
        })

    rostered = [p for p in players if p["owner"] in all_entry_ids]
    alerts, target_positions = [], []
    fit_defs = sum(1 for p in my_squad if p["position"] == "DEF" and p["avail_factor"] >= 0.9)
    fit_fwds = sum(1 for p in my_squad if p["position"] == "FWD" and p["avail_factor"] >= 0.9)
    if fit_defs < 3:
        alerts.append(f"🛡️ DEF Depth Emergency: Only {fit_defs} defender(s) 100% fit for the upcoming round. Immediate cover required.")
        target_positions.append("DEF")
    if fit_fwds < 1:
        alerts.append("⚡ FWD Availability Crisis: 0 fit strikers currently available in your squad.")
        target_positions.append("FWD")

    for pk in ["DEF", "MID", "FWD"]:
        s_vals = [p["ppg"] for p in my_squad if p["position"] == pk]
        l_vals = [p["ppg"] for p in rostered if p["position"] == pk]
        s_avg = round(sum(s_vals) / len(s_vals), 1) if s_vals else 0.0
        l_avg = round(sum(l_vals) / len(l_vals), 1) if l_vals else 0.0
        if s_avg < l_avg - 0.7:
            alerts.append(f"⚠️ {pk} Production Deficit: Your {pk} unit averages {s_avg:.1f} PPG vs the league average of {l_avg:.1f} PPG.")
            if pk not in target_positions:
                target_positions.append(pk)

    if not target_positions:
        target_positions = ["DEF", "MID", "FWD"]

    top_pts_ids = {p["id"] for p in sorted(my_squad, key=lambda x: x["total_points"], reverse=True)[:3]}
    top_ppg_ids = {p["id"] for p in sorted(my_squad, key=lambda x: x["ppg"], reverse=True)[:3]}
    top_form_ids = {p["id"] for p in sorted(my_squad, key=lambda x: x["form"], reverse=True)[:2]}
    untouchables = top_pts_ids.union(top_ppg_ids).union(top_form_ids)

    droppable = sorted(
        [p for p in my_squad if p["id"] not in untouchables],
        key=lambda x: ((x["ppg"] * 1.5) + (x["form"] * 1.0)) * x["avail_factor"]
    )

    if focus == "DEF Only":
        cand_waivers = sorted(
            [w for w in waiver_pool if w["position"] == "DEF" and w["avail_factor"] >= 0.6 and w["total_points"] >= 5],
            key=lambda x: x["starter_rating"], reverse=True
        )[:10]
    elif focus == "MID Only":
        cand_waivers = sorted(
            [w for w in waiver_pool if w["position"] == "MID" and w["avail_factor"] >= 0.6 and w["total_points"] >= 5],
            key=lambda x: x["starter_rating"], reverse=True
        )[:10]
    elif focus == "FWD Only":
        cand_waivers = sorted(
            [w for w in waiver_pool if w["position"] == "FWD" and w["avail_factor"] >= 0.6 and w["total_points"] >= 5],
            key=lambda x: x["starter_rating"], reverse=True
        )[:10]
    elif focus == "All Outfield":
        cand_waivers = sorted(
            [w for w in waiver_pool if w["position"] in ["DEF", "MID", "FWD"] and w["avail_factor"] >= 0.6 and w["total_points"] >= 5],
            key=lambda x: x["starter_rating"], reverse=True
        )[:10]
    else:
        # Squad Needs (Auto): Prioritise flagged positions while guaranteeing DEF, MID & FWD coverage
        eligible_pool = [w for w in waiver_pool if w["position"] in ["DEF", "MID", "FWD"] and w["avail_factor"] >= 0.6 and w["total_points"] >= 5]
        need_set = set(target_positions)
        picked = []
        picked_ids = set()

        # 1. Take top 4 from flagged need position(s) first
        need_cands = sorted(
            [w for w in eligible_pool if w["position"] in need_set],
            key=lambda x: x["starter_rating"], reverse=True
        )
        for w in need_cands[:4]:
            picked.append(w)
            picked_ids.add(w["id"])

        # 2. Ensure at least 2 options per outfield position (DEF, MID, FWD)
        for pk in ["DEF", "MID", "FWD"]:
            pos_cands = sorted(
                [w for w in eligible_pool if w["position"] == pk and w["id"] not in picked_ids],
                key=lambda x: x["starter_rating"], reverse=True
            )
            have_cnt = sum(1 for x in picked if x["position"] == pk)
            for w in pos_cands[:max(0, 2 - have_cnt)]:
                if len(picked) < 10:
                    picked.append(w)
                    picked_ids.add(w["id"])

        # 3. Fill remaining slots up to 10 with highest rated overall (boosting flagged needs)
        rem_cands = sorted(
            [w for w in eligible_pool if w["id"] not in picked_ids],
            key=lambda x: x["starter_rating"] + (2.0 if x["position"] in need_set else 0.0),
            reverse=True
        )
        for w in rem_cands:
            if len(picked) >= 10:
                break
            picked.append(w)
            picked_ids.add(w["id"])

        cand_waivers = sorted(
            picked,
            key=lambda x: (0 if x["position"] in need_set else 1, -x["starter_rating"])
        )

    scraped_clubs, _ = _scrape_external_predicted_xis(static_data, force=False) if "_scrape_external_predicted_xis" in globals() else ({}, "")
    prev1_elems = prev1.get("elements", {}) if isinstance(prev1, dict) else {}
    club_rosters_pred = {}
    for raw_elem in static_data.get("elements", []):
        tid = raw_elem.get("team")
        if not tid:
            continue
        eid = raw_elem["id"]
        pos_str = pos_map.get(raw_elem.get("element_type", 1), "MID")
        avail = get_availability_multiplier(raw_elem)
        form_val = float(raw_elem.get("form") or 0.0)
        ppg_val = float(raw_elem.get("points_per_game") or 0.0)
        ict_val = float(raw_elem.get("ict_index") or 0.0)
        mins_season = safe_int(raw_elem.get("minutes", 0))
        prev_st = (prev1_elems.get(str(eid)) or prev1_elems.get(eid) or {}).get("stats", {})
        prev_mins = safe_int(prev_st.get("minutes", 0))
        if avail <= 0.0:
            r_score = -999.0
        else:
            prev_start_bonus = 18.0 if prev_mins >= 60 else (6.0 if prev_mins > 0 else 0.0)
            mins_bonus = min(12.0, mins_season / 65.0)
            r_score = (prev_start_bonus + mins_bonus + (ppg_val * 2.2) + (form_val * 1.8) + (ict_val * 0.04)) * avail
        club_rosters_pred.setdefault(tid, []).append({
            "id": eid,
            "Pos": pos_str,
            "avail": avail,
            "rank_score": r_score
        })

    pred_xi_ids = set()
    for tid, c_list in club_rosters_pred.items():
        roster = sorted(c_list, key=lambda x: x["rank_score"], reverse=True)
        by_id = {p["id"]: p for p in roster}
        s_ids = scraped_clubs.get(tid, [])
        seed_p = [by_id[pid] for pid in s_ids if pid in by_id and by_id[pid]["avail"] > 0]
        u_ids = {p["id"] for p in seed_p}

        c_gks = [p for p in seed_p if p["Pos"] == "GKP"][:1]
        c_defs = [p for p in seed_p if p["Pos"] == "DEF"][:5]
        c_mids = [p for p in seed_p if p["Pos"] == "MID"][:5]
        c_fwds = [p for p in seed_p if p["Pos"] == "FWD"][:3]

        rem_p = [p for p in roster if p["id"] not in u_ids and p["avail"] > 0]
        if not c_gks:
            gk_c = next((p for p in rem_p if p["Pos"] == "GKP"), None)
            if gk_c:
                c_gks.append(gk_c); u_ids.add(gk_c["id"])
                rem_p = [p for p in rem_p if p["id"] != gk_c["id"]]
        while len(c_defs) < 3:
            d_c = next((p for p in rem_p if p["Pos"] == "DEF"), None)
            if not d_c: break
            c_defs.append(d_c); u_ids.add(d_c["id"])
            rem_p = [p for p in rem_p if p["id"] != d_c["id"]]
        while len(c_mids) < 2:
            m_c = next((p for p in rem_p if p["Pos"] == "MID"), None)
            if not m_c: break
            c_mids.append(m_c); u_ids.add(m_c["id"])
            rem_p = [p for p in rem_p if p["id"] != m_c["id"]]
        while len(c_fwds) < 1:
            f_c = next((p for p in rem_p if p["Pos"] == "FWD"), None)
            if not f_c: break
            c_fwds.append(f_c); u_ids.add(f_c["id"])
            rem_p = [p for p in rem_p if p["id"] != f_c["id"]]

        cur_xi = c_gks + c_defs + c_mids + c_fwds
        for p in rem_p:
            if len(cur_xi) >= 11:
                break
            if p["Pos"] == "DEF" and len(c_defs) < 5:
                c_defs.append(p); cur_xi.append(p); u_ids.add(p["id"])
            elif p["Pos"] == "MID" and len(c_mids) < 5:
                c_mids.append(p); cur_xi.append(p); u_ids.add(p["id"])
            elif p["Pos"] == "FWD" and len(c_fwds) < 3:
                c_fwds.append(p); cur_xi.append(p); u_ids.add(p["id"])

        for p in cur_xi:
            pred_xi_ids.add(p["id"])

    waiver_rows = []
    for w_cand in cand_waivers:
        pos_drops = [d for d in droppable if d["position"] == w_cand["position"]]
        drop_p = pos_drops[0] if pos_drops else (droppable[0] if droppable else None)
        if drop_p:
            f_diff = round(w_cand["form"] - drop_p["form"], 1)
            p_diff = round(w_cand["ppg"] - drop_p["ppg"], 1)
            f_str = f"+{f_diff:.1f}" if f_diff > 0 else f"{f_diff:.1f}"
            p_str = f"+{p_diff:.1f}" if p_diff > 0 else f"{p_diff:.1f}"
            if drop_p["avail_factor"] < 1.0 and w_cand["avail_factor"] == 1.0:
                rat = f"Fit Cover ({f_str} Form)"
            elif f_diff > 1.5:
                rat = f"Form Spike ({f_str} Form)"
            else:
                rat = f"{p_str} PPG baseline"
            waiver_rows.append({
                "target": f"{w_cand['web_name']} ({w_cand['club']})",
                "pos": w_cand["position"],
                "pred_xi": "✅" if w_cand["id"] in pred_xi_ids else "❌",
                "form": f"{w_cand['form']:.1f}", "ppg": f"{w_cand['ppg']:.1f}",
                "next_3": w_cand["next_3"], "drop": f"{drop_p['web_name']} ({drop_p['club']})",
                "drop_status": drop_p["health_status"], "rationale": rat
            })

    mgr_name = entry_label_map.get(sel_entry_id, "Selected Squad").split(" (")[0]
    return {
        "locked": False,
        "selected_entry_id": sel_entry_id,
        "manager_name": mgr_name,
        "current_gw": current_gw,
        "target_gw": t_gw,
        "future_gws": future_gws,
        "xi_proj_sum": xi_proj_sum,
        "pitch_data": pitch_data,
        "xi_table": xi_table,
        "bench_table": bench_table,
        "alerts": alerts,
        "waivers": waiver_rows
    }

# ==========================================
# 6. TRADE HUB (STRICTLY ISOLATED BY LEAGUE)
# ==========================================
trade_file = base_dir / "trade_block.json"

def load_trade_block_file():
    upstash_url = os.getenv("UPSTASH_URL")
    upstash_token = os.getenv("UPSTASH_TOKEN")
    if upstash_url and upstash_token:
        clean_url = upstash_url.rstrip("/")
        try:
            headers = {"Authorization": f"Bearer {upstash_token}"}
            resp = requests.get(f"{clean_url}/get/cdp_trade_block", headers=headers, timeout=6)
            if resp.status_code == 200:
                res_str = resp.json().get("result")
                if res_str:
                    data = json.loads(res_str)
                    if isinstance(data, list):
                        return data
        except Exception:
            pass

    if trade_file.exists():
        try:
            with open(trade_file, "r", encoding="utf-8") as tf:
                data = json.load(tf)
                if isinstance(data, list):
                    return data
        except Exception:
            pass
    return []

def save_trade_block_file(listings):
    upstash_url = os.getenv("UPSTASH_URL")
    upstash_token = os.getenv("UPSTASH_TOKEN")
    if upstash_url and upstash_token:
        clean_url = upstash_url.rstrip("/")
        try:
            headers = {"Authorization": f"Bearer {upstash_token}"}
            requests.post(f"{clean_url}/set/cdp_trade_block", data=json.dumps(listings), headers=headers, timeout=6)
        except Exception:
            pass

    try:
        with open(trade_file, "w", encoding="utf-8") as tf:
            json.dump(listings, tf, indent=2, ensure_ascii=False)
    except Exception:
        pass

@app.get("/api/trade_hub")
def get_trade_hub(league_id: int = 63, alias: str = ""):
    clean_alias = alias.strip()
    user_league_id = MANAGER_LEAGUES.get(clean_alias, league_id)
    league_key = LEAGUE_ID_TO_KEY.get(user_league_id, "CDP (Crème Dellar Prem)")

    static_data = cached_fpl_static()
    league_details, element_status = cached_league_data(user_league_id)
    all_fixtures = cached_all_fixtures()

    pos_map = {item["id"]: item["singular_name_short"] for item in static_data["element_types"]}
    team_map = {item["id"]: item["short_name"] for item in static_data["teams"]}

    entries = league_details.get("league_entries", []) if league_details else []
    entry_options = {}
    teams_list = []
    matched_entry_id = None
    for e in entries:
        eid = e["entry_id"]
        m_alias = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
        t_name = e.get("entry_name", "Team")
        entry_options[eid] = {"alias": m_alias, "team_name": t_name}
        teams_list.append({"entry_id": eid, "label": f"{m_alias} ({t_name})"})
        if m_alias.lower() == clean_alias.lower():
            matched_entry_id = eid

    can_manage = bool(matched_entry_id)
    active_entry_id = matched_entry_id
    active_manager_alias = entry_options[active_entry_id]["alias"] if active_entry_id in entry_options else clean_alias

    def get_next_3(tid):
        if not all_fixtures or not tid: return "TBD"
        up = sorted([f for f in all_fixtures if not f.get("finished", False) and (f.get("team_h") == tid or f.get("team_a") == tid)], key=lambda x: (x.get("event") or 99, x.get("kickoff_time") or ""))[:3]
        if not up: return "None"
        return ", ".join([f"{team_map.get(f.get('team_a'), 'OPP')} (H)" if f.get("team_h") == tid else f"{team_map.get(f.get('team_h'), 'OPP')} (A)" for f in up])

    owner_map = {item["element"]: item.get("owner") for item in (element_status or {}).get("element_status", [])}
    players = []
    for raw_elem in static_data.get("elements", []):
        eid = raw_elem["id"]
        if eid not in owner_map: continue
        owner = owner_map[eid]
        tid = raw_elem.get("team")
        pos_str = pos_map.get(raw_elem.get("element_type", 1), "MID")
        form_val = round(float(raw_elem.get("form") or 0.0), 1)
        ppg_val = round(float(raw_elem.get("points_per_game") or 0.0), 1)
        ict_val = round(float(raw_elem.get("ict_index") or 0.0), 1)
        tot_pts = safe_int(raw_elem.get("total_points", 0))
        avail = round(get_availability_multiplier(raw_elem), 1)
        t_val = round(((ppg_val * 2.0) + (form_val * 1.8) + (ict_val * 0.05)) * avail, 1)

        players.append({
            "id": eid,
            "web_name": str(raw_elem.get("web_name", "Unknown")),
            "position": pos_str,
            "club": str(team_map.get(tid, "PL")).upper(),
            "owner": owner,
            "owner_alias": entry_options.get(owner, {}).get("alias", "Free Agent"),
            "status": get_health_label(raw_elem),
            "avail_factor": avail,
            "total_points": tot_pts,
            "ppg": ppg_val,
            "form": form_val,
            "next_3": get_next_3(tid),
            "trade_value": t_val
        })

    players_sorted = sorted(players, key=lambda x: x["total_points"], reverse=True)
    my_squad = [p for p in players_sorted if p["owner"] == active_entry_id] if active_entry_id else []

    raw_listings = load_trade_block_file()
    league_listings = []
    for item in raw_listings:
        item_lkey = str(item.get("league_key", ""))
        item_lid = safe_int(item.get("league_id", 0))
        mgr_l_id = MANAGER_LEAGUES.get(str(item.get("manager_alias", "")).strip(), 0)
        if item_lid == user_league_id or item_lkey == league_key or mgr_l_id == user_league_id:
            league_listings.append({
                **item,
                "div": league_key.split(" ")[0]
            })

    return {
        "league_key": league_key,
        "can_manage": can_manage,
        "active_manager_alias": active_manager_alias,
        "matched_entry_id": matched_entry_id,
        "listings": league_listings,
        "my_squad": my_squad,
        "teams": teams_list,
        "players": players_sorted
    }

def broadcast_trade_alert(league_key, mgr_alias, p_name, p_club, p_pos, notes, player_id, league_aliases):
    try:
        subs_registry = upstash_get_json("cdp_push_subs_v2", {})
        if subs_registry:
            div_short = league_key.split(" ")[0]
            unique_tag = f"trade-{player_id}-{int(time.time())}"
            for other_mgr in league_aliases:
                if other_mgr.lower() != mgr_alias.lower():
                    send_push_to_manager(
                        subs_registry,
                        other_mgr,
                        f"🤝 Transfer List: {mgr_alias} ({div_short})",
                        f"{p_name} ({p_club} - {p_pos}) is on the block! Notes: {notes}",
                        tag=unique_tag
                    )
            upstash_set_json("cdp_push_subs_v2", subs_registry)
    except Exception as e:
        print("Trade push error:", e)

@app.post("/api/trade_hub/add")
async def add_trade_hub_item(request: Request, background_tasks: BackgroundTasks):
    body = await request.json()
    alias = str(body.get("alias", "")).strip()
    user_league_id = MANAGER_LEAGUES.get(alias, int(body.get("league_id", 63)))
    league_key = LEAGUE_ID_TO_KEY.get(user_league_id, "CDP (Crème Dellar Prem)")
    player_id = int(body.get("player_id", 0))
    notes = str(body.get("notes", "Open to offers")).strip() or "Open to offers"

    static_data = cached_fpl_static()
    league_details, _ = cached_league_data(user_league_id)

    pos_map = {item["id"]: item["singular_name_short"] for item in static_data["element_types"]}
    team_map = {item["id"]: item["short_name"] for item in static_data["teams"]}
    p_obj = next((el for el in static_data.get("elements", []) if el["id"] == player_id), None)
    if not p_obj:
        return {"status": "error"}

    team_name = "Team"
    mgr_alias = alias
    league_aliases = []
    
    for e in (league_details or {}).get("league_entries", []):
        m_a = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
        league_aliases.append(m_a)
        if m_a.lower() == alias.lower():
            team_name = e.get("entry_name", "Team")
            mgr_alias = m_a

    listings = load_trade_block_file()
    listings = [t for t in listings if not (t.get("player_id") == player_id and t.get("manager_alias") == mgr_alias)]
    
    p_name = str(p_obj.get("web_name", "Unknown"))
    p_club = str(team_map.get(p_obj.get("team"), "PL")).upper()
    p_pos = str(pos_map.get(p_obj.get("element_type", 1), "MID"))

    listings.append({
        "player_id": player_id,
        "player_name": p_name,
        "club": p_club,
        "position": p_pos,
        "manager_alias": mgr_alias,
        "team_name": team_name,
        "league_id": user_league_id,
        "league_key": league_key,
        "notes": notes,
        "date": datetime.now().strftime("%d %b")
    })
    save_trade_block_file(listings)

    background_tasks.add_task(
        broadcast_trade_alert,
        league_key, mgr_alias, p_name, p_club, p_pos, notes, player_id, league_aliases
    )

    return {"status": "ok"}


@app.post("/api/trade_hub/remove")
async def remove_trade_hub_item(request: Request):
    body = await request.json()
    alias = str(body.get("alias", "")).strip().lower()
    player_id = str(body.get("player_id", "")).strip()
    
    listings = load_trade_block_file()
    kept_listings = []
    
    for t in listings:
        t_pid = str(t.get("player_id", "")).strip()
        t_alias = str(t.get("manager_alias", "")).strip().lower()
        if t_pid == player_id and t_alias == alias:
            continue
        kept_listings.append(t)
        
    save_trade_block_file(kept_listings)
    return {"status": "ok"}


def load_trade_proposals():
    data = upstash_get_json("cdp_trade_proposals_v1", [])
    return data if isinstance(data, list) else []

def save_trade_proposals(proposals):
    upstash_set_json("cdp_trade_proposals_v1", proposals[-100:])

@app.get("/api/trade_hub/proposals")
def get_trade_proposals(league_id: int = 63, alias: str = ""):
    clean_alias = alias.strip()
    user_lid = MANAGER_LEAGUES.get(clean_alias, league_id)
    all_props = load_trade_proposals()
    div_props = [p for p in all_props if safe_int(p.get("league_id", 0)) == user_lid]
    return {"proposals": list(reversed(div_props))}

@app.post("/api/trade_hub/propose")
async def propose_trade_offer(request: Request, background_tasks: BackgroundTasks):
    body = await request.json()
    sender = str(body.get("sender", "")).strip()
    receiver = str(body.get("receiver", "")).strip()
    user_lid = MANAGER_LEAGUES.get(sender, safe_int(body.get("league_id", 63)))
    div_short = LEAGUE_ID_TO_KEY.get(user_lid, "CDP").split(" ")[0]

    send_ids = [safe_int(x) for x in (body.get("send_ids") or []) if safe_int(x) > 0]
    recv_ids = [safe_int(x) for x in (body.get("receive_ids") or []) if safe_int(x) > 0]
    send_names = [str(x) for x in (body.get("send_names") or [])]
    recv_names = [str(x) for x in (body.get("receive_names") or [])]
    notes = str(body.get("notes", "")).strip()
    counter_to_id = str(body.get("counter_to_id", "")).strip()

    if not sender or not receiver or not send_ids or not recv_ids:
        return {"status": "error", "message": "Select at least one player on each side and a target manager."}

    proposals = load_trade_proposals()
    if counter_to_id:
        for p in proposals:
            if str(p.get("id")) == counter_to_id and p.get("status") == "Pending":
                p["status"] = f"Countered by {sender}"

    prop_id = f"tr-{int(time.time() * 1000)}"
    new_prop = {
        "id": prop_id,
        "league_id": user_lid,
        "div": div_short,
        "sender": sender,
        "receiver": receiver,
        "send_ids": send_ids,
        "receive_ids": recv_ids,
        "send_names": send_names,
        "receive_names": recv_names,
        "notes": notes,
        "status": "Pending",
        "is_counter": bool(counter_to_id),
        "created_at": datetime.now().strftime("%d %b, %H:%M")
    }
    proposals.append(new_prop)
    save_trade_proposals(proposals)

    def _notify_receiver():
        subs_registry = upstash_get_json("cdp_push_subs_v2", {})
        if subs_registry:
            s_str = ", ".join(send_names)
            r_str = ", ".join(recv_names)
            prefix = "🔄 Counter Offer" if counter_to_id else "📨 New Trade Offer"
            msg_body = f"{sender} offers {s_str} for your {r_str}" + (f" | \"{notes}\"" if notes else "")
            send_push_to_manager(subs_registry, receiver, f"{prefix} from {sender} ({div_short})", msg_body, tag=prop_id)

    background_tasks.add_task(_notify_receiver)
    return {"status": "ok", "proposal": new_prop}

@app.post("/api/trade_hub/respond")
async def respond_trade_offer(request: Request, background_tasks: BackgroundTasks):
    body = await request.json()
    prop_id = str(body.get("id", "")).strip()
    action = str(body.get("action", "")).strip().lower()
    actor = str(body.get("alias", "")).strip()

    proposals = load_trade_proposals()
    target = next((p for p in proposals if str(p.get("id")) == prop_id), None)
    if not target:
        return {"status": "error", "message": "Proposal not found."}

    if action == "accept":
        target["status"] = "Accepted"
    elif action == "reject":
        target["status"] = "Rejected"
    elif action == "withdraw":
        target["status"] = "Withdrawn"
    else:
        return {"status": "error", "message": "Invalid action."}

    target["resolved_at"] = datetime.now().strftime("%d %b, %H:%M")
    save_trade_proposals(proposals)

    def _notify_resolution():
        subs_registry = upstash_get_json("cdp_push_subs_v2", {})
        if not subs_registry:
            return
        s_mgr = target.get("sender", "")
        r_mgr = target.get("receiver", "")
        div_short = target.get("div", "CDP")
        s_str = ", ".join(target.get("send_names") or [])
        r_str = ", ".join(target.get("receive_names") or [])

        if action == "accept":
            # Notify the proposer and broadcast to the division
            league_details, _ = cached_league_data(safe_int(target.get("league_id", 63)))
            for e in (league_details or {}).get("league_entries", []):
                m_a = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
                send_push_to_manager(
                    subs_registry,
                    m_a,
                    f"🤝 TRADE AGREED ({div_short}): {s_mgr} ⇄ {r_mgr}",
                    f"{s_mgr} sends {s_str} to {r_mgr} for {r_str}! Lock it in on the official FPL site.",
                    tag=f"tr-acc-{prop_id}"
                )
        elif action == "reject":
            send_push_to_manager(
                subs_registry,
                s_mgr,
                f"❌ Trade Offer Declined by {r_mgr}",
                f"{r_mgr} rejected your offer of {s_str} for {r_str}.",
                tag=f"tr-rej-{prop_id}"
            )

    background_tasks.add_task(_notify_resolution)
    return {"status": "ok"}


@ttl_cache(60)
def fetch_draft_league_transactions(league_id: int):
    try:
        url = f"https://draft.premierleague.com/api/draft/league/{league_id}/transactions"
        r = requests.get(url, timeout=5)
        if r.status_code == 200:
            return r.json().get("transactions", [])
    except Exception:
        pass
    return []

@app.get("/api/waiver_ticker")
def get_waiver_ticker(league_id: int = 63, alias: str = "", gw: str = "0"):
    clean_alias = alias.strip()
    user_lid = safe_int(league_id) if safe_int(league_id) in (63, 320, 378, 240) else MANAGER_LEAGUES.get(clean_alias, 63)
    div_short = LEAGUE_ID_TO_KEY.get(user_lid, "CDP").split(" ")[0]

    static_data = cached_fpl_static() or {}
    league_details, _ = cached_league_data(user_lid)
    current_gw, _ = detect_current_gw(league_details)

    pos_map = {item["id"]: item["singular_name_short"] for item in static_data.get("element_types", [])}
    team_map = {item["id"]: item["short_name"] for item in static_data.get("teams", [])}
    element_lookup = {item["id"]: item for item in static_data.get("elements", [])}

    entry_to_alias = {}
    for e in (league_details or {}).get("league_entries", []):
        m_a = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
        if e.get("entry_id"):
            entry_to_alias[safe_int(e["entry_id"])] = m_a
        if e.get("id"):
            entry_to_alias[safe_int(e["id"])] = m_a

    raw_tx = fetch_draft_league_transactions(user_lid) or []
    all_tx_gws = sorted(list({safe_int(t.get("event")) for t in raw_tx if safe_int(t.get("event")) > 0}), reverse=True)
    default_gw = all_tx_gws[0] if all_tx_gws else current_gw

    sel_gw_str = str(gw).strip().lower()
    if sel_gw_str in ("0", ""):
        target_gw = default_gw
        filtered_tx = [t for t in raw_tx if safe_int(t.get("event")) == target_gw]
        selected_val = str(target_gw)
    elif sel_gw_str == "all":
        filtered_tx = raw_tx
        selected_val = "all"
    else:
        target_gw = safe_int(sel_gw_str)
        filtered_tx = [t for t in raw_tx if safe_int(t.get("event")) == target_gw]
        selected_val = str(target_gw)

    # Identify who won each player in each GW so rejected "di" claims can show who sniped them
    sniped_by_map = {}
    for t in filtered_tx:
        if t.get("result") == "a":
            ev_num = safe_int(t.get("event"))
            el_in = safe_int(t.get("element_in"))
            mgr_win = entry_to_alias.get(safe_int(t.get("entry")), "Manager")
            sniped_by_map[(ev_num, el_in)] = mgr_win

    def fmt_player(eid):
        el = element_lookup.get(safe_int(eid), {})
        if not el:
            return "Unknown"
        name = el.get("web_name", "Unknown")
        club = team_map.get(el.get("team"), "PL")
        pos = pos_map.get(el.get("element_type", 1), "MID")
        return f"{name} ({club} • {pos})"

    rows_approved = []
    rows_rejected = []
    for t in sorted(filtered_tx, key=lambda x: safe_int(x.get("id")), reverse=True):
        ev_num = safe_int(t.get("event"))
        mgr = entry_to_alias.get(safe_int(t.get("entry")), "Manager")
        el_in = safe_int(t.get("element_in"))
        el_out = safe_int(t.get("element_out"))
        kind_lbl = "Waiver" if str(t.get("kind", "")).lower() == "w" else "Free Agent"
        res_code = str(t.get("result", "")).lower()

        if res_code == "a":
            rows_approved.append({
                "gw": ev_num,
                "manager": mgr,
                "type": kind_lbl,
                "player_in": fmt_player(el_in),
                "player_out": fmt_player(el_out),
                "status": "✅ Approved"
            })
        else:
            sniper = sniped_by_map.get((ev_num, el_in))
            if res_code == "di" and sniper:
                reason = f"❌ Sniped by {sniper}"
            elif res_code == "di":
                reason = "❌ Player In already claimed"
            elif res_code == "do":
                reason = "⚠️ Player Out already swapped"
            else:
                reason = "❌ Rejected"
            rows_rejected.append({
                "gw": ev_num,
                "manager": mgr,
                "type": kind_lbl,
                "player_in": fmt_player(el_in),
                "player_out": fmt_player(el_out),
                "reason": reason
            })

    return {
        "league_id": user_lid,
        "div": div_short,
        "all_gws": all_tx_gws or [current_gw],
        "selected": selected_val,
        "approved": rows_approved,
        "rejected": rows_rejected
    }


@app.get("/api/player_hub")
def get_player_hub(league_id: int = 63):
    static_data = cached_fpl_static()
    league_details, element_status = cached_league_data(league_id)
    all_fixtures = cached_all_fixtures()

    pos_map = {item["id"]: item["singular_name_short"] for item in static_data["element_types"]}
    team_map = {item["id"]: item["short_name"] for item in static_data["teams"]}
    team_full_map = {item["id"]: item["name"] for item in static_data["teams"]}

    matches = league_details.get("matches", []) if league_details else []
    fin_events = sorted(list({m["event"] for m in matches if m.get("finished", False)}))
    last_5_gws, last_5_lookup = _get_last_5_gw_lookup(fin_events)

    entries = league_details.get("league_entries", []) if league_details else []
    entry_alias_map = {}
    for e in entries:
        eid = e["entry_id"]
        m_alias = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
        entry_alias_map[eid] = m_alias

    def fmt_fdr_opp(f, tid):
        is_home = (f.get("team_h") == tid)
        opp_id = f.get("team_a") if is_home else f.get("team_h")
        opp_lbl = f"{team_map.get(opp_id, 'OPP')} ({'H' if is_home else 'A'})"
        diff = safe_int(f.get("team_h_difficulty", 3) if is_home else f.get("team_a_difficulty", 3))
        color = "#22c55e" if diff <= 2 else ("#f59e0b" if diff == 3 else "#ef4444")
        return f"<span style='color:{color}; font-weight:800;'>{opp_lbl}</span>"

    def get_next_3(tid):
        if not all_fixtures or not tid: return ""
        up = sorted([f for f in all_fixtures if not f.get("finished", False) and (f.get("team_h") == tid or f.get("team_a") == tid)], key=lambda x: (x.get("event") or 99, x.get("kickoff_time") or ""))[:3]
        if not up: return ""
        return " • ".join([fmt_fdr_opp(f, tid) for f in up])

    owner_map = {item["element"]: item.get("owner") for item in (element_status or {}).get("element_status", [])}
    
    players = []
    for raw_elem in static_data.get("elements", []):
        eid = raw_elem["id"]
        owner = owner_map.get(eid)
        tid = raw_elem.get("team")
        pos_str = pos_map.get(raw_elem.get("element_type", 1), "MID")
        club_short = str(team_map.get(tid, "PL")).upper()
        pal = GK_PALETTE.get(club_short, {"bg": "#facc15", "text": "#000000", "border": "#ffffff"}) if pos_str == "GKP" else CLUB_PALETTE.get(club_short, {"bg": "#1e293b", "text": "#ffffff", "border": "#ffffff"})
        full_n = f"{raw_elem.get('first_name', '')} {raw_elem.get('second_name', '')}".strip() or str(raw_elem.get("web_name", "Unknown"))
        owner_str = entry_alias_map.get(owner, "Free Agent") if owner else "Free Agent"

        players.append({
            "id": eid,
            "name": str(raw_elem.get("web_name", "Unknown")),
            "full_name": full_n,
            "pos": pos_str,
            "club": club_short,
            "club_full": str(team_full_map.get(tid, club_short)),
            "bg": pal["bg"],
            "text": pal["text"],
            "border": pal["border"],
            "pts": safe_int(raw_elem.get("total_points", 0)),
            "proj": "0.0",
            "form": round(float(raw_elem.get("form") or 0.0), 1),
            "ppg": round(float(raw_elem.get("points_per_game") or 0.0), 1),
            "mins": safe_int(raw_elem.get("minutes", 0)),
            "g": safe_int(raw_elem.get("goals_scored", 0)),
            "a": safe_int(raw_elem.get("assists", 0)),
            "cs": safe_int(raw_elem.get("clean_sheets", 0)),
            "gc": safe_int(raw_elem.get("goals_conceded", 0)),
            "bonus": safe_int(raw_elem.get("bonus", 0)),
            "saves": safe_int(raw_elem.get("saves", 0)),
            "yc": safe_int(raw_elem.get("yellow_cards", 0)),
            "rc": safe_int(raw_elem.get("red_cards", 0)),
            "p_saved": safe_int(raw_elem.get("penalties_saved", 0)),
            "p_missed": safe_int(raw_elem.get("penalties_missed", 0)),
            "last_5_str": _format_last_5_pts(eid, last_5_gws, last_5_lookup),
            "next_3": get_next_3(tid),
            "owner": owner_str,
            "status": get_health_label(raw_elem),
            "injury_forecast": build_injury_forecast(raw_elem),
            "is_season_card": True
        })

    return {"league_id": league_id, "players": players}

# ==========================================
# 7. GACS (GOALS, ASSISTS & CLEAN SHEETS)
# ==========================================
@ttl_cache(180)
def compute_gacs_for_gw(league_id: int, gw_num: int):
    static_data = cached_fpl_static()
    league_details, _ = cached_league_data(league_id)
    all_fixtures = cached_all_fixtures()
    entries = league_details.get("league_entries", []) if league_details else []

    pos_map = {item["id"]: item["singular_name_short"] for item in static_data["element_types"]}
    team_map = {item["id"]: item["short_name"] for item in static_data["teams"]}
    element_lookup = {item["id"]: item for item in static_data["elements"]}

    live_data = cached_live_event(gw_num)
    live_elements = live_data.get("elements", {}) if live_data else {}
    club_minutes = {}
    for elem_str_id, e_info in live_elements.items():
        try:
            c_id = element_lookup.get(int(elem_str_id), {}).get("team")
            if c_id:
                club_minutes[c_id] = club_minutes.get(c_id, 0) + safe_int(e_info.get("stats", {}).get("minutes", 0))
        except Exception:
            pass

    def eval_entry(e):
        alias = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
        picks = cached_entry_event(e.get("entry_id"), gw_num)
        if not picks:
            return {"manager": alias, "goals": 0, "assists": 0, "cs": 0}
        s_recs, b_recs, _, _, _, _, _, _ = full_evaluate_lineup(picks, live_elements, element_lookup, club_minutes, pos_map, team_map, gw_num, all_fixtures)
        active_xi, _ = split_squad_records(s_recs, b_recs)
        g = sum(safe_int(p.get("G", 0)) for p in active_xi)
        a = sum(safe_int(p.get("A", 0)) for p in active_xi)
        cs = sum(safe_int(p.get("CS", 0)) for p in active_xi if p.get("Pos") in ["GKP", "DEF"])
        return {"manager": alias, "goals": g, "assists": a, "cs": cs}

    with ThreadPoolExecutor(max_workers=8) as ex:
        rows = list(ex.map(eval_entry, entries))
    return sorted(rows, key=lambda x: x["manager"].lower())

@app.get("/api/gacs")
def get_gacs(league_id: int = 63, gw: str = "all"):
    league_details, _ = cached_league_data(league_id)
    current_gw, _ = detect_current_gw(league_details)
    gw_list = list(range(current_gw, 0, -1))

    if str(gw).lower() in ["all", "0", ""]:
        totals = {}
        with ThreadPoolExecutor(max_workers=8) as ex:
            gw_results = list(ex.map(lambda g: compute_gacs_for_gw(league_id, g), range(1, current_gw + 1)))
        for gw_rows in gw_results:
            for r in gw_rows:
                m = r["manager"]
                if m not in totals:
                    totals[m] = {"manager": m, "goals": 0, "assists": 0, "cs": 0}
                totals[m]["goals"] += r["goals"]
                totals[m]["assists"] += r["assists"]
                totals[m]["cs"] += r["cs"]
        rows = sorted(list(totals.values()), key=lambda x: x["manager"].lower())
        selected_val = "all"
    else:
        try:
            chosen_gw = int(gw) if int(gw) > 0 else current_gw
        except Exception:
            chosen_gw = current_gw
        rows = compute_gacs_for_gw(league_id, chosen_gw)
        selected_val = str(chosen_gw)

    return {"all_gws": gw_list, "selected": selected_val, "rows": rows}

# ==========================================
# 8. DISCIPLINARY
# ==========================================
@ttl_cache(180)
def compute_disciplinary_for_gw(league_id: int, gw_num: int):
    static_data = cached_fpl_static()
    league_details, _ = cached_league_data(league_id)
    entries = league_details.get("league_entries", []) if league_details else []
    matches = league_details.get("matches", []) if league_details else []

    pos_map = {item["id"]: item["singular_name_short"] for item in static_data["element_types"]}
    team_map = {item["id"]: item["short_name"] for item in static_data["teams"]}
    element_lookup = {item["id"]: item for item in static_data["elements"]}

    live_data = cached_live_event(gw_num)
    live_elements = live_data.get("elements", {}) if live_data else {}
    club_minutes = {}
    for elem_str_id, e_info in live_elements.items():
        try:
            c_id = element_lookup.get(int(elem_str_id), {}).get("team")
            if c_id:
                club_minutes[c_id] = club_minutes.get(c_id, 0) + safe_int(e_info.get("stats", {}).get("minutes", 0))
        except Exception:
            pass

    def eval_mgr_disc(e):
        l_id = e["id"]
        alias = engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
        picks = cached_entry_event(e.get("entry_id"), gw_num)
        if not picks:
            return l_id, {"Manager": alias, "YC": 0, "RC": 0, "Pts_Lost": 0, "Score": 0}
        s_recs, b_recs, live_score, _, _, _, _, _ = full_evaluate_lineup(picks, live_elements, element_lookup, club_minutes, pos_map, team_map, gw_num, None)
        active_xi, _ = split_squad_records(s_recs, b_recs)
        yc = sum(safe_int(p.get("YC", 0)) for p in active_xi)
        rc = sum(safe_int(p.get("RC", 0)) for p in active_xi)
        pts_lost = (yc * 1) + (rc * 3)
        return l_id, {"Manager": alias, "YC": yc, "RC": rc, "Pts_Lost": pts_lost, "Score": live_score}

    with ThreadPoolExecutor(max_workers=8) as ex:
        mgr_data = dict(ex.map(eval_mgr_disc, entries))

    gw_matches = [m for m in matches if m.get("event") == gw_num]
    match_lookup = {}
    for m in gw_matches:
        t1, t2 = m.get("league_entry_1"), m.get("league_entry_2")
        is_fin = m.get("finished", False)
        s1 = safe_int(m.get("league_entry_1_points", mgr_data.get(t1, {}).get("Score", 0))) if is_fin else mgr_data.get(t1, {}).get("Score", 0)
        s2 = safe_int(m.get("league_entry_2_points", mgr_data.get(t2, {}).get("Score", 0))) if is_fin else mgr_data.get(t2, {}).get("Score", 0)
        match_lookup[t1] = (t2, s1, s2)
        match_lookup[t2] = (t1, s2, s1)

    rows = []
    for l_id, info in mgr_data.items():
        yc, rc, pts_lost = info["YC"], info["RC"], info["Pts_Lost"]
        m_info = match_lookup.get(l_id)
        if m_info:
            opp_id, my_s, opp_s = m_info
            opp_alias = mgr_data.get(opp_id, {}).get("Manager", "Opponent")
            act_res = "W" if my_s > opp_s else ("L" if my_s < opp_s else "D")
            no_card_s = my_s + pts_lost
            no_card_res = "W" if no_card_s > opp_s else ("L" if no_card_s < opp_s else "D")
            if pts_lost > 0 and act_res != no_card_res:
                pts_map = {"W": 3, "D": 1, "L": 0}
                cost_l_pts = pts_map[no_card_res] - pts_map[act_res]
                impact_str = f"Yes ({no_card_res} → {act_res}, -{cost_l_pts} pt{'s' if cost_l_pts > 1 else ''})"
                changed_flag = 1
            else:
                cost_l_pts = 0
                impact_str = "No"
                changed_flag = 0
            match_str = f"{act_res} ({my_s} - {opp_s} vs {opp_alias})"
        else:
            match_str, impact_str, changed_flag, cost_l_pts = "N/A", "No", 0, 0

        rows.append({
            "manager": info["Manager"],
            "yc": yc,
            "rc": rc,
            "card_pts": -pts_lost if pts_lost > 0 else 0,
            "matchup": match_str,
            "impact": impact_str,
            "changed_flag": changed_flag,
            "league_pts_cost": cost_l_pts
        })

    return sorted(rows, key=lambda x: x["manager"].lower())

@app.get("/api/disciplinary")
def get_disciplinary(league_id: int = 63, gw: str = "0"):
    league_details, _ = cached_league_data(league_id)
    current_gw, _ = detect_current_gw(league_details)
    gw_list = list(range(current_gw, 0, -1))

    if str(gw).lower() == "all":
        entries = league_details.get("league_entries", []) if league_details else []
        totals = {
            engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", "")): {
                "manager": engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", "")),
                "yc": 0, "rc": 0, "total_card_pts": 0, "results_changed": 0, "league_pts_cost": 0
            }
            for e in entries
        }
        swings_rows, pw_rows = [], []

        with ThreadPoolExecutor(max_workers=8) as ex:
            all_gw_data = list(ex.map(lambda g: (g, compute_disciplinary_for_gw(league_id, g)), range(1, current_gw + 1)))

        for g_num, g_rows in all_gw_data:
            for r in g_rows:
                m = r["manager"]
                if m in totals:
                    totals[m]["yc"] += r["yc"]
                    totals[m]["rc"] += r["rc"]
                    totals[m]["total_card_pts"] += r["card_pts"]
                    totals[m]["results_changed"] += r["changed_flag"]
                    totals[m]["league_pts_cost"] += r["league_pts_cost"]
                pw_rows.append({
                    "gw": f"GW {g_num}", "manager": m, "yc": r["yc"], "rc": r["rc"],
                    "card_pts": r["card_pts"], "matchup": r["matchup"], "impact": r["impact"]
                })
                if r["changed_flag"] > 0:
                    swings_rows.append({
                        "gw": f"GW {g_num}", "manager": m, "matchup": r["matchup"],
                        "yc": r["yc"], "rc": r["rc"], "card_pts": r["card_pts"], "impact": r["impact"]
                    })

        season_rows = sorted(list(totals.values()), key=lambda x: (x["total_card_pts"], -x["yc"]))
        return {
            "mode": "all",
            "all_gws": gw_list,
            "selected": "all",
            "season_rows": season_rows,
            "swings_rows": swings_rows,
            "pw_rows": pw_rows,
            "managers": sorted(list(totals.keys()))
        }
    else:
        try:
            chosen_gw = int(gw) if int(gw) > 0 else current_gw
        except Exception:
            chosen_gw = current_gw
        gw_rows = compute_disciplinary_for_gw(league_id, chosen_gw)
        return {
            "mode": "single",
            "all_gws": gw_list,
            "selected": str(chosen_gw),
            "gw_rows": gw_rows
        }

# ==========================================
# 9. NEWSLETTERS (PDF TO PNG RENDERER)
# ==========================================
def find_newsletter_pdf(doc_type: str):
    filename = "latest_cup.pdf" if doc_type == "cup" else "latest_league.pdf"
    candidates = [
        newsletters_folder / filename,
        base_dir / "Newsletters" / filename,
        base_dir / "newsletters" / filename,
        assets_folder / "Newsletters" / filename,
        assets_folder / filename,
        base_dir / filename
    ]
    return next((p for p in candidates if p.exists() and p.is_file()), None)

import gc
import threading

_PDF_RENDER_LOCK = threading.Lock()
_NEWSLETTER_PNG_CACHE = {}

@app.get("/api/newsletters")
def get_newsletter_info(doc: str = "league"):
    pdf_path = find_newsletter_pdf(doc)
    if not pdf_path:
        return {"exists": False, "message": f"File '{'latest_cup.pdf' if doc == 'cup' else 'latest_league.pdf'}' not found in Newsletters or Assets folder."}
    if pdfium is None:
        return {"exists": False, "message": "pypdfium2 is not installed on the server."}
    pdf_doc = None
    try:
        with _PDF_RENDER_LOCK:
            pdf_doc = pdfium.PdfDocument(pdf_path)
            num_pages = len(pdf_doc)
        mtime = int(pdf_path.stat().st_mtime)
        pages = [f"/api/newsletter_page/{doc}/{i}?t={mtime}" for i in range(num_pages)]
        return {"exists": True, "pages": pages, "pdf_url": f"/api/newsletter_pdf/{doc}?t={mtime}"}
    except Exception as e:
        return {"exists": False, "message": f"Error reading PDF: {str(e)}"}
    finally:
        if pdf_doc is not None:
            try:
                pdf_doc.close()
            except Exception:
                pass

@app.get("/api/newsletter_page/{doc}/{page_num}")
def get_newsletter_page_image(doc: str, page_num: int):
    pdf_path = find_newsletter_pdf(doc)
    if not pdf_path or pdfium is None:
        return Response(status_code=404)
    try:
        mtime = int(pdf_path.stat().st_mtime)
        cache_key = (str(pdf_path), mtime, page_num)
        if cache_key in _NEWSLETTER_PNG_CACHE:
            cached_bytes, cached_media = _NEWSLETTER_PNG_CACHE[cache_key]
            return Response(
                content=cached_bytes,
                media_type=cached_media,
                headers={"Cache-Control": "public, max-age=86400"}
            )

        with _PDF_RENDER_LOCK:
            if cache_key in _NEWSLETTER_PNG_CACHE:
                cached_bytes, cached_media = _NEWSLETTER_PNG_CACHE[cache_key]
                return Response(
                    content=cached_bytes,
                    media_type=cached_media,
                    headers={"Cache-Control": "public, max-age=86400"}
                )
            pdf_doc = None
            page = None
            bitmap = None
            pil_img = None
            try:
                pdf_doc = pdfium.PdfDocument(pdf_path)
                page = pdf_doc[page_num]
                bitmap = page.render(scale=1.75)
                pil_img = bitmap.to_pil()
                buf = io.BytesIO()
                try:
                    pil_img.save(buf, format="WEBP", quality=82, method=4)
                    img_bytes = buf.getvalue()
                    media_type = "image/webp"
                except Exception:
                    buf = io.BytesIO()
                    pil_img.convert("RGB").save(buf, format="JPEG", quality=85, optimize=True)
                    img_bytes = buf.getvalue()
                    media_type = "image/jpeg"
            finally:
                if pil_img is not None:
                    try:
                        pil_img.close()
                    except Exception:
                        pass
                if bitmap is not None:
                    try:
                        bitmap.close()
                    except Exception:
                        pass
                if page is not None:
                    try:
                        page.close()
                    except Exception:
                        pass
                if pdf_doc is not None:
                    try:
                        pdf_doc.close()
                    except Exception:
                        pass
                gc.collect()

            if len(_NEWSLETTER_PNG_CACHE) >= 16:
                _NEWSLETTER_PNG_CACHE.pop(next(iter(_NEWSLETTER_PNG_CACHE)), None)
            _NEWSLETTER_PNG_CACHE[cache_key] = (img_bytes, media_type)

        return Response(
            content=img_bytes,
            media_type=media_type,
            headers={"Cache-Control": "public, max-age=86400"}
        )
    except Exception:
        return Response(status_code=404)

@app.get("/api/newsletter_pdf/{doc}")
def get_newsletter_raw_pdf(doc: str):
    pdf_path = find_newsletter_pdf(doc)
    if not pdf_path:
        return Response(status_code=404)
    return FileResponse(pdf_path, media_type="application/pdf", filename=pdf_path.name)

# ==========================================
# 10. POWER RANKINGS
# ==========================================
def find_power_rankings_file():
    valid_exts = [".ods", ".xlsx", ".xls", ".csv"]
    for folder in [assets_folder, base_dir]:
        if folder.exists() and folder.is_dir():
            for f in folder.iterdir():
                if f.is_file() and f.suffix.lower() in valid_exts and "power" in f.name.lower():
                    return f
    return None

def format_df_clean(df):
    if df is None or df.empty:
        return [], []
    formatted = df.copy()
    drop_cols = [c for c in formatted.columns if str(c).strip().lower() in ("week rank", "week_rank", "weekly rank")]
    if drop_cols:
        formatted = formatted.drop(columns=drop_cols)
    for col in formatted.columns:
        def clean_cell(val):
            if pd.isna(val) or str(val).strip().lower() in ["nan", "none", ""]:
                return ""
            try:
                f_val = float(str(val).strip().replace(",", ""))
                if math.isnan(f_val) or math.isinf(f_val): return ""
                if f_val % 1 == 0:
                    return str(int(round(f_val)))
                return f"{f_val:.1f}"
            except Exception:
                return str(val)
        formatted[col] = [clean_cell(v) for v in formatted[col]]
    cols = [str(c).strip() for c in formatted.columns]
    rows = formatted.values.tolist()
    return cols, rows

@app.get("/api/power_rankings")
def get_power_rankings():
    target_file = find_power_rankings_file()
    if not target_file:
        return {"exists": False, "message": "No Power Rankings spreadsheet found. Place 'Power Rankings.ods', .xlsx or .csv in your Assets folder."}
    try:
        ext = target_file.suffix.lower()
        if ext == ".csv":
            sheets_dict = {target_file.stem: pd.read_csv(target_file)}
        elif ext == ".ods":
            sheets_dict = pd.read_excel(target_file, sheet_name=None, engine="odf")
        else:
            sheets_dict = pd.read_excel(target_file, sheet_name=None, engine="openpyxl")

        sheets_out = []
        for name, df in sheets_dict.items():
            if df is not None and not df.empty:
                cols, rows = format_df_clean(df)
                sheets_out.append({"name": str(name), "columns": cols, "rows": rows})
        return {"exists": True, "filename": target_file.name, "sheets": sheets_out}
    except Exception as e:
        return {"exists": False, "message": f"Error reading {target_file.name}: {str(e)}"}

@app.get("/api/power_rankings/download")
def download_power_rankings():
    target_file = find_power_rankings_file()
    if not target_file:
        return Response(status_code=404)
    return FileResponse(target_file, filename=target_file.name, media_type="application/octet-stream")

# ==========================================
# 10.5 ASTERISK* MASTER ARCHIVES
# ==========================================
_ASTERISK_CACHE = {"mtime": 0, "data": None}

def find_asterisk_file():
    valid_exts = [".xlsx", ".xls", ".ods"]
    for folder in [base_dir, assets_folder]:
        if folder.exists() and folder.is_dir():
            for f in folder.iterdir():
                if f.is_file() and f.suffix.lower() in valid_exts and "asterisk" in f.name.lower():
                    return f
    return None

def _clean_ast_val(v):
    if v is None or pd.isna(v):
        return ""
    s = str(v).strip()
    if s.lower() in ["nan", "none", ""]:
        return ""
    try:
        f = float(s.replace(",", ""))
        if math.isnan(f) or math.isinf(f):
            return ""
        if f % 1 == 0:
            return str(int(round(f)))
        return f"{f:.2f}".rstrip("0").rstrip(".")
    except Exception:
        return s

def _compute_mgr_streaks(lg_seq):
    best_w, best_l, best_unb, best_wless = (0, "", ""), (0, "", ""), (0, "", ""), (0, "", "")
    cur_w, cur_l, cur_unb, cur_wless = [0, "", ""], [0, "", ""], [0, "", ""], [0, "", ""]
    for lbl, res in lg_seq:
        if res == "W":
            if cur_w[0] == 0: cur_w[1] = lbl
            cur_w[0] += 1; cur_w[2] = lbl
            if cur_w[0] > best_w[0]: best_w = tuple(cur_w)
        else:
            cur_w = [0, "", ""]

        if res == "L":
            if cur_l[0] == 0: cur_l[1] = lbl
            cur_l[0] += 1; cur_l[2] = lbl
            if cur_l[0] > best_l[0]: best_l = tuple(cur_l)
        else:
            cur_l = [0, "", ""]

        if res in ["W", "D"]:
            if cur_unb[0] == 0: cur_unb[1] = lbl
            cur_unb[0] += 1; cur_unb[2] = lbl
            if cur_unb[0] > best_unb[0]: best_unb = tuple(cur_unb)
        else:
            cur_unb = [0, "", ""]

        if res in ["D", "L"]:
            if cur_wless[0] == 0: cur_wless[1] = lbl
            cur_wless[0] += 1; cur_wless[2] = lbl
            if cur_wless[0] > best_wless[0]: best_wless = tuple(cur_wless)
        else:
            cur_wless = [0, "", ""]

    return {
        "max_w": best_w[0], "max_w_span": f"{best_w[1]} → {best_w[2]}" if best_w[0] else "-", "cur_w": cur_w[0],
        "max_l": best_l[0], "max_l_span": f"{best_l[1]} → {best_l[2]}" if best_l[0] else "-", "cur_l": cur_l[0],
        "max_unb": best_unb[0], "max_unb_span": f"{best_unb[1]} → {best_unb[2]}" if best_unb[0] else "-", "cur_unb": cur_unb[0],
        "max_wless": best_wless[0], "max_wless_span": f"{best_wless[1]} → {best_wless[2]}" if best_wless[0] else "-", "cur_wless": cur_wless[0]
    }

def build_asterisk_payload(target_file: Path):
    ext = target_file.suffix.lower()
    if ext == ".ods":
        import sys, importlib
        if "odf.opendocument" in sys.modules and not hasattr(sys.modules["odf.opendocument"], "OpenDocument"):
            sys.modules.pop("odf.opendocument", None)
            importlib.import_module("odf.opendocument")
        xls = pd.ExcelFile(target_file, engine="odf")
    else:
        xls = pd.ExcelFile(target_file, engine="openpyxl")
    sheet_names = set(xls.sheet_names)

    # 1. Trophies & Finishes from qPlayerProfiles / qPlayerSeasonFinishes
    trophies_map = {}
    if "qPlayerProfiles" in sheet_names:
        df_prof = pd.read_excel(xls, sheet_name="qPlayerProfiles")
        for _, r in df_prof.iterrows():
            p = _clean_ast_val(r.get("Player"))
            if not p: continue
            trophies_map[p] = {
                "all_league_titles": safe_int(r.get("AllLeagueTitles")),
                "cdp_titles": safe_int(r.get("CDPLeagueTitles")),
                "sdm_titles": safe_int(r.get("SDMLeagueTitles")),
                "bdr_titles": safe_int(r.get("BDRLeagueTitles")),
                "lde_titles": safe_int(r.get("LDELeagueTitles")),
                "cup_titles": safe_int(r.get("CupTitles")),
                "bucket_titles": safe_int(r.get("BucketTitles")),
                "promotions": safe_int(r.get("Promotions")),
                "relegations": safe_int(r.get("Relegations"))
            }

    finishes_map = {}
    season_cols = ["S01", "S02", "S03", "S04", "S05", "S06", "S07", "S08", "S09", "S10"]
    if "qPlayerSeasonFinishes" in sheet_names:
        df_fin = pd.read_excel(xls, sheet_name="qPlayerSeasonFinishes")
        season_cols = [c for c in df_fin.columns if str(c).startswith("S")]
        for _, r in df_fin.iterrows():
            p = _clean_ast_val(r.get("Player"))
            if not p: continue
            finishes_map[p] = {
                sc: (safe_int(r[sc]) if pd.notna(r[sc]) and str(r[sc]).strip() != "" else None)
                for sc in season_cols
            }

    # 2. Live Calculation from Matches Tab
    mgr_stats = {}
    compact_matches = []
    if "Matches" in sheet_names:
        df_m = pd.read_excel(xls, sheet_name="Matches")
        played = df_m[df_m["Score1"].notna() & df_m["Score2"].notna()].copy()
        played["GW_num"] = pd.to_numeric(played["GW"], errors="coerce").fillna(0).astype(int)
        played = played.sort_values(by=["Season", "GW_num", "MatchID"])

        def init_mgr(name):
            if name not in mgr_stats:
                mgr_stats[name] = {
                    "player": name, "seasons": set(),
                    "all_gp": 0, "all_w": 0, "all_d": 0, "all_l": 0, "all_pf": 0, "all_pa": 0,
                    "all_g": 0, "all_a": 0, "all_cs": 0, "all_high": 0, "all_low": 999, "all_big_win": 0,
                    "lg_gp": 0, "lg_w": 0, "lg_d": 0, "lg_l": 0, "lg_pf": 0, "lg_pa": 0, "lg_pts": 0,
                    "lg_g": 0, "lg_a": 0, "lg_cs": 0, "lg_high": 0, "lg_big_win": 0,
                    "cup_gp": 0, "cup_w": 0, "cup_d": 0, "cup_l": 0,
                    "bucket_gp": 0, "bucket_w": 0, "bucket_d": 0, "bucket_l": 0,
                    "opp_all": {}, "opp_lg": {}, "lg_seq": []
                }

        for _, r in played.iterrows():
            p1 = _clean_ast_val(r.get("Player1"))
            p2 = _clean_ast_val(r.get("Player2"))
            if not p1 or not p2: continue
            s1, s2 = safe_int(r.get("Score1")), safe_int(r.get("Score2"))
            season = _clean_ast_val(r.get("Season"))
            gw = safe_int(r.get("GW_num"))
            comp = _clean_ast_val(r.get("Comp"))
            div = _clean_ast_val(r.get("Division")) or _clean_ast_val(r.get("Stage"))
            g1, a1, cs1 = safe_int(r.get("Goals1")), safe_int(r.get("Assists1")), safe_int(r.get("CS1"))
            g2, a2, cs2 = safe_int(r.get("Goals2")), safe_int(r.get("Assists2")), safe_int(r.get("CS2"))

            compact_matches.append([season, gw, comp, div, p1, p2, s1, s2])

            for me, opp, ms, os_val, mg, ma, mcs in [(p1, p2, s1, s2, g1, a1, cs1), (p2, p1, s2, s1, g2, a2, cs2)]:
                init_mgr(me)
                st = mgr_stats[me]
                st["seasons"].add(season)
                st["all_gp"] += 1; st["all_pf"] += ms; st["all_pa"] += os_val
                st["all_g"] += mg; st["all_a"] += ma; st["all_cs"] += mcs
                if ms > st["all_high"]: st["all_high"] = ms
                if ms < st["all_low"]: st["all_low"] = ms
                if ms > os_val:
                    st["all_w"] += 1
                    if (ms - os_val) > st["all_big_win"]: st["all_big_win"] = ms - os_val
                    res = "W"
                elif ms < os_val:
                    st["all_l"] += 1; res = "L"
                else:
                    st["all_d"] += 1; res = "D"

                oa = st["opp_all"].setdefault(opp, {"w": 0, "d": 0, "l": 0})
                oa[res.lower()] += 1

                if comp.lower() == "league":
                    st["lg_gp"] += 1; st["lg_pf"] += ms; st["lg_pa"] += os_val
                    st["lg_g"] += mg; st["lg_a"] += ma; st["lg_cs"] += mcs
                    if ms > st["lg_high"]: st["lg_high"] = ms
                    if res == "W":
                        st["lg_w"] += 1; st["lg_pts"] += 3
                        if (ms - os_val) > st["lg_big_win"]: st["lg_big_win"] = ms - os_val
                    elif res == "D":
                        st["lg_d"] += 1; st["lg_pts"] += 1
                    else:
                        st["lg_l"] += 1
                    ol = st["opp_lg"].setdefault(opp, {"w": 0, "d": 0, "l": 0})
                    ol[res.lower()] += 1
                    st["lg_seq"].append((f"{season} GW{gw}", res))
                elif comp.lower() == "cup":
                    st["cup_gp"] += 1
                    if res == "W": st["cup_w"] += 1
                    elif res == "D": st["cup_d"] += 1
                    else: st["cup_l"] += 1
                elif comp.lower() in ["bucket", "plate"]:
                    st["bucket_gp"] += 1
                    if res == "W": st["bucket_w"] += 1
                    elif res == "D": st["bucket_d"] += 1
                    else: st["bucket_l"] += 1

    profiles_out = {}
    streaks_list = []
    for p_name in sorted(mgr_stats.keys(), key=lambda x: x.lower()):
        st = mgr_stats[p_name]
        s_list = sorted(list(st["seasons"]))
        strk = _compute_mgr_streaks(st["lg_seq"])
        streaks_list.append({"player": p_name, **strk})

        bunny_all = max(st["opp_all"].items(), key=lambda x: (x[1]["w"], -x[1]["l"]), default=("-", {"w": 0}))
        nem_all = max(st["opp_all"].items(), key=lambda x: (x[1]["l"], -x[1]["w"]), default=("-", {"l": 0}))
        bunny_lg = max(st["opp_lg"].items(), key=lambda x: (x[1]["w"], -x[1]["l"]), default=("-", {"w": 0}))
        nem_lg = max(st["opp_lg"].items(), key=lambda x: (x[1]["l"], -x[1]["w"]), default=("-", {"l": 0}))

        t_info = trophies_map.get(p_name, {
            "all_league_titles": 0, "cdp_titles": 0, "sdm_titles": 0, "bdr_titles": 0, "lde_titles": 0,
            "cup_titles": 0, "bucket_titles": 0, "promotions": 0, "relegations": 0
        })

        profiles_out[p_name] = {
            "player": p_name,
            "seasons_played": len(s_list),
            "first_season": s_list[0] if s_list else "-",
            "all_gp": st["all_gp"], "all_w": st["all_w"], "all_d": st["all_d"], "all_l": st["all_l"],
            "all_win_pct": round((st["all_w"] / max(1, st["all_gp"])) * 100, 1),
            "all_pf": st["all_pf"], "all_pa": st["all_pa"], "all_diff": st["all_pf"] - st["all_pa"],
            "all_avg": round(st["all_pf"] / max(1, st["all_gp"]), 2),
            "all_high": st["all_high"], "all_low": (st["all_low"] if st["all_low"] < 999 else 0),
            "all_big_win": st["all_big_win"],
            "all_g": st["all_g"], "all_a": st["all_a"], "all_cs": st["all_cs"],
            "lg_gp": st["lg_gp"], "lg_w": st["lg_w"], "lg_d": st["lg_d"], "lg_l": st["lg_l"],
            "lg_win_pct": round((st["lg_w"] / max(1, st["lg_gp"])) * 100, 1),
            "lg_pf": st["lg_pf"], "lg_pa": st["lg_pa"], "lg_diff": st["lg_pf"] - st["lg_pa"],
            "lg_pts": st["lg_pts"], "lg_avg": round(st["lg_pf"] / max(1, st["lg_gp"]), 2),
            "lg_high": st["lg_high"], "lg_big_win": st["lg_big_win"],
            "lg_g": st["lg_g"], "lg_a": st["lg_a"], "lg_cs": st["lg_cs"],
            "cup_gp": st["cup_gp"], "cup_w": st["cup_w"], "cup_d": st["cup_d"], "cup_l": st["cup_l"],
            "bucket_gp": st["bucket_gp"], "bucket_w": st["bucket_w"], "bucket_d": st["bucket_d"], "bucket_l": st["bucket_l"],
            "bunny_all": f"{bunny_all[0]} ({bunny_all[1]['w']}W)" if bunny_all[1].get("w", 0) > 0 else "-",
            "nemesis_all": f"{nem_all[0]} ({nem_all[1]['l']}L)" if nem_all[1].get("l", 0) > 0 else "-",
            "bunny_lg": f"{bunny_lg[0]} ({bunny_lg[1]['w']}W)" if bunny_lg[1].get("w", 0) > 0 else "-",
            "nemesis_lg": f"{nem_lg[0]} ({nem_lg[1]['l']}L)" if nem_lg[1].get("l", 0) > 0 else "-",
            "streaks": strk,
            "trophies": t_info,
            "finishes": finishes_map.get(p_name, {sc: None for sc in season_cols})
        }

    streaks_list = sorted(streaks_list, key=lambda x: (-x["max_w"], x["player"].lower()))

    # 3. Palmares & Records
    honours_rows, awards_rows = [], []
    if "Palmares & Records" in sheet_names:
        df_pal = pd.read_excel(xls, sheet_name="Palmares & Records", header=None)
        for idx in range(1, min(39, len(df_pal))):
            row = df_pal.iloc[idx]
            cat = _clean_ast_val(row[0])
            if not cat: continue
            vals = [_clean_ast_val(row[c]) for c in range(1, 10)]
            honours_rows.append({"is_section": not any(vals), "category": cat, "values": vals})

        for idx in range(0, min(10, len(df_pal))):
            row = df_pal.iloc[idx]
            aw = _clean_ast_val(row[11]) if len(row) > 11 else ""
            if not aw or aw.lower() == "award": continue
            vals = [_clean_ast_val(row[c]) for c in range(12, min(20, len(row)))]
            awards_rows.append({"award": aw, "values": vals})

    # 4. Coefficient Model
    coef_rolling, coef_raw, coef_leaders = [], [], []
    if "Coefficient Model" in sheet_names:
        df_cm = pd.read_excel(xls, sheet_name="Coefficient Model", header=None)
        if len(df_cm) > 7:
            coef_leaders = [_clean_ast_val(df_cm.iloc[7, c]) for c in range(2, 11)]
        for idx in range(9, min(49, len(df_cm))):
            row = df_cm.iloc[idx]
            player = _clean_ast_val(row[1])
            if not player: continue
            coef_rolling.append({
                "rank": _clean_ast_val(row[0]),
                "player": player,
                "seasons": [_clean_ast_val(row[c]) for c in range(2, 11)],
                "latest": _clean_ast_val(row[11]),
                "status": _clean_ast_val(row[12]) if len(row) > 12 else ""
            })
        for idx in range(52, min(93, len(df_cm))):
            row = df_cm.iloc[idx]
            player = _clean_ast_val(row[0])
            if not player or player.lower() in ["player", "editable rules"]:
                if player.lower() == "editable rules": break
                continue
            coef_raw.append({
                "player": player,
                "seasons": [_clean_ast_val(row[c]) for c in range(1, 10)]
            })

    # 5. Draft Archive & Draft Positions
    draft_boards = {}
    if "Draft Archive" in sheet_names:
        df_da = pd.read_excel(xls, sheet_name="Draft Archive", header=None)
        for base_r in [0, 40, 80, 120, 160]:
            if base_r >= len(df_da): continue
            s_label = _clean_ast_val(df_da.iloc[base_r, 0])
            if not s_label: continue
            draft_boards[s_label] = {}
            for div_offset, col_offset in [(1, 0), (1, 10), (20, 0), (20, 10)]:
                r_div = base_r + div_offset
                if r_div + 17 >= len(df_da): continue
                div_name = _clean_ast_val(df_da.iloc[r_div, col_offset])
                if not div_name: continue
                mgrs = [_clean_ast_val(df_da.iloc[r_div + 2, col_offset + c]) for c in range(1, 9)]
                rounds = []
                for rd in range(1, 16):
                    r_idx = r_div + 2 + rd
                    picks = [_clean_ast_val(df_da.iloc[r_idx, col_offset + c]) for c in range(1, 9)]
                    rounds.append({"round": rd, "picks": picks})
                draft_boards[s_label][div_name] = {"managers": mgrs, "rounds": rounds}

    draft_pos = []
    if "Draft Positions" in sheet_names:
        df_dp = pd.read_excel(xls, sheet_name="Draft Positions", header=None)
        for idx in range(3, len(df_dp)):
            row = df_dp.iloc[idx]
            p = _clean_ast_val(row[0])
            if not p: continue
            draft_pos.append({
                "player": p,
                "s6": _clean_ast_val(row[1]), "s7": _clean_ast_val(row[2]), "s8": _clean_ast_val(row[3]),
                "s9": _clean_ast_val(row[4]), "s10": _clean_ast_val(row[5]),
                "earliest": _clean_ast_val(row[6]), "latest": _clean_ast_val(row[7]), "avg": _clean_ast_val(row[8])
            })

    # 6. Season Bios, HoF & Archive Narratives
    bios, hof_list, narratives = [], [], []
    if "Season Bios" in sheet_names:
        df_sb = pd.read_excel(xls, sheet_name="Season Bios", header=None)
        for idx in range(len(df_sb)):
            row = df_sb.iloc[idx]
            s_title = _clean_ast_val(row[0])
            s_yr = _clean_ast_val(row[1])
            s_txt = str(row[2]).strip() if len(row) > 2 and pd.notna(row[2]) else ""
            if s_title and s_txt:
                bios.append({"season": s_title, "years": s_yr, "text": s_txt})

    if "HoF" in sheet_names:
        df_hof = pd.read_excel(xls, sheet_name="HoF")
        for _, r in df_hof.iterrows():
            p = _clean_ast_val(r.get("Player"))
            if p:
                hof_list.append({
                    "season": _clean_ast_val(r.get("Season")),
                    "player": p,
                    "contributor": _clean_ast_val(r.get("Contributor")),
                    "moment": _clean_ast_val(r.get("Moment"))
                })

    if "Archive Narratives" in sheet_names:
        df_nar = pd.read_excel(xls, sheet_name="Archive Narratives")
        for _, r in df_nar.iterrows():
            txt = _clean_ast_val(r.get("Narrative"))
            if txt:
                narratives.append({
                    "num": _clean_ast_val(r.get("No.")),
                    "category": _clean_ast_val(r.get("Category")),
                    "text": txt
                })

    return {
        "exists": True,
        "filename": target_file.name,
        "managers": sorted(list(profiles_out.keys()), key=lambda x: x.lower()),
        "season_cols": season_cols,
        "profiles": profiles_out,
        "matches": compact_matches,
        "streaks": streaks_list,
        "honours": honours_rows,
        "awards": awards_rows,
        "coef_leaders": coef_leaders,
        "coef_rolling": coef_rolling,
        "coef_raw": coef_raw,
        "draft_boards": draft_boards,
        "draft_positions": draft_pos,
        "bios": bios,
        "hof": hof_list,
        "narratives": narratives
    }

@app.get("/api/asterisk")
def get_asterisk_archive():
    target_file = find_asterisk_file()
    if not target_file:
        return {"exists": False, "message": "Asterisk.xlsx not found in root or Assets folder."}
    try:
        mtime = target_file.stat().st_mtime
        if _ASTERISK_CACHE["data"] is not None and _ASTERISK_CACHE["mtime"] == mtime:
            return _ASTERISK_CACHE["data"]
        payload = build_asterisk_payload(target_file)
        _ASTERISK_CACHE["mtime"] = mtime
        _ASTERISK_CACHE["data"] = payload
        return payload
    except Exception as e:
        return {"exists": False, "message": f"Error reading {target_file.name}: {str(e)}"}

@app.get("/api/asterisk/download")
def download_asterisk_archive():
    target_file = find_asterisk_file()
    if not target_file:
        return Response(status_code=404)
    return FileResponse(target_file, filename=target_file.name, media_type="application/octet-stream")

# ==========================================
# 11. CUP & BUCKET COMPETITION (32 TEAMS)
# ==========================================
@ttl_cache(300)
def cached_32_teams_registry():
    return engine.get_all_32_teams_registry()

@ttl_cache(600)
def load_cup_matches_df():
    valid_exts = [".ods", ".xlsx", ".xls", ".csv"]
    target_file = None
    for folder in [assets_folder, base_dir]:
        if folder.exists() and folder.is_dir():
            for f in folder.iterdir():
                if f.is_file() and f.suffix.lower() in valid_exts and "cupmatch" in f.name.lower().replace(" ", "").replace("_", ""):
                    target_file = f
                    break
        if target_file:
            break
    if not target_file or not target_file.exists():
        return None
    ext = target_file.suffix.lower()
    try:
        if ext == ".csv":
            df = pd.read_csv(target_file)
        elif ext == ".ods":
            df = pd.read_excel(target_file, engine="odf")
        else:
            df = pd.read_excel(target_file, sheet_name=0, engine="openpyxl")
        df.columns = [str(c).strip().title() for c in df.columns]
        df["Week"] = pd.to_numeric(df["Week"], errors="coerce").fillna(0).astype(int)
        return df
    except Exception:
        return None

@ttl_cache(60)
def evaluate_cup_manager_gw(manager_alias: str, gw_num: int):
    teams_reg = cached_32_teams_registry() or {}
    static_data = cached_fpl_static()
    all_fixtures = cached_all_fixtures()
    t_info = teams_reg.get(str(manager_alias).strip().lower())
    if not static_data or not t_info or not t_info.get("entry_id"):
        return {
            "score": 0, "proj": 0.0, "high_player": 0,
            "s_recs": [], "b_recs": [], "act": [], "inact": [],
            "in_play": 0, "ytp": 0, "bench_pts": 0, "opt": 0
        }

    pos_map = {item["id"]: item["singular_name_short"] for item in static_data["element_types"]}
    team_map = {item["id"]: item["short_name"] for item in static_data["teams"]}
    element_lookup = {item["id"]: item for item in static_data["elements"]}

    picks = cached_entry_event(t_info["entry_id"], gw_num)
    live_data = cached_live_event(gw_num)
    live_elements = live_data.get("elements", {}) if live_data else {}

    club_minutes = {}
    for elem_str_id, e_info in live_elements.items():
        try:
            c_id = element_lookup.get(int(elem_str_id), {}).get("team")
            if c_id:
                club_minutes[c_id] = club_minutes.get(c_id, 0) + safe_int(e_info.get("stats", {}).get("minutes", 0))
        except Exception:
            pass

    s_recs, b_recs, live_score, proj_score, in_play, ytp, bench_pts, opt_score = full_evaluate_lineup(
        picks, live_elements, element_lookup, club_minutes, pos_map, team_map, gw_num, all_fixtures
    )
    act, inact = split_squad_records(s_recs, b_recs)
    max_p = max([safe_int(p.get("Pts", 0)) for p in act], default=0)

    return {
        "score": safe_int(live_score),
        "proj": float(proj_score),
        "high_player": max_p,
        "s_recs": s_recs,
        "b_recs": b_recs,
        "act": act,
        "inact": inact,
        "in_play": in_play,
        "ytp": ytp,
        "bench_pts": safe_int(bench_pts),
        "opt": safe_int(opt_score)
    }

@app.get("/api/cup_matches")
def get_cup_matches(gw: str = "0", manager: str = "All"):
    cup_df = load_cup_matches_df()
    if cup_df is None or cup_df.empty:
        return {"exists": False, "message": "No 'cupmatches' spreadsheet found in your Assets folder."}

    static_data = cached_fpl_static()
    all_fixtures = cached_all_fixtures() or []
    league_details, _ = cached_league_data(63)
    current_gw, _ = detect_current_gw(league_details)
    teams_reg = cached_32_teams_registry() or {}
    team_map = {item["id"]: item["short_name"] for item in static_data["teams"]} if static_data else {}

    all_cup_gws = sorted([int(w) for w in cup_df["Week"].unique() if pd.notna(w) and int(w) > 0])
    if current_gw in all_cup_gws:
        default_cup_gw = current_gw
    else:
        past_gws = [w for w in all_cup_gws if w <= current_gw]
        default_cup_gw = max(past_gws) if past_gws else (all_cup_gws[0] if all_cup_gws else 1)

    try:
        req_gw = int(gw)
    except Exception:
        req_gw = 0
    selected_gw = req_gw if req_gw in all_cup_gws else default_cup_gw

    unique_mgrs = set()
    for _, r in cup_df.iterrows():
        t1 = str(r.get("Team 1", "")).strip()
        t2 = str(r.get("Team 2", "")).strip()
        if t1 and t1.lower() != "nan": unique_mgrs.add(t1)
        if t2 and t2.lower() != "nan": unique_mgrs.add(t2)
    all_managers = sorted(list(unique_mgrs), key=lambda x: x.lower())

    mgr_clean = str(manager).strip()
    is_mgr_mode = bool(mgr_clean and mgr_clean.lower() != "all")

    if is_mgr_mode:
        filtered_df = cup_df[
            (cup_df["Team 1"].astype(str).str.strip().str.lower() == mgr_clean.lower()) |
            (cup_df["Team 2"].astype(str).str.strip().str.lower() == mgr_clean.lower())
        ].copy()
        filtered_df = filtered_df[filtered_df["Week"] > 0].sort_values(by="Week", ascending=False)
    else:
        filtered_df = cup_df[cup_df["Week"] == selected_gw].copy()

    match_rows = []
    pairs_to_eval = set()
    for _, r in filtered_df.iterrows():
        m1 = str(r.get("Team 1", "")).strip()
        m2 = str(r.get("Team 2", "")).strip()
        w_num = safe_int(r.get("Week", 0))
        if not m1 or not m2 or m1.lower() == "nan" or m2.lower() == "nan" or w_num <= 0:
            continue
        match_rows.append((w_num, m1, m2, str(r.get("Stage", "")).strip(), str(r.get("Leg", "")).strip()))
        pairs_to_eval.add((m1, w_num))
        pairs_to_eval.add((m2, w_num))

    cached_32_teams_registry()
    for w_warm in {w_num for (_, w_num) in pairs_to_eval}:
        cached_live_event(w_warm)

    eval_cache = {}
    with ThreadPoolExecutor(max_workers=10) as ex:
        futures = {ex.submit(evaluate_cup_manager_gw, m_alias, w_num): (m_alias, w_num) for (m_alias, w_num) in pairs_to_eval}
        for fut in futures:
            k = futures[fut]
            try:
                eval_cache[k] = fut.result()
            except Exception:
                eval_cache[k] = evaluate_cup_manager_gw("", 0)

    def calc_win_prob(live1, proj1, to_play1, live2, proj2, to_play2, is_finished):
        if is_finished:
            return (100, 0) if live1 > live2 else ((0, 100) if live2 > live1 else (50, 50))
        total_left = to_play1 + to_play2
        if total_left == 0:
            diff = abs(live1 - live2)
            return ((99, 1) if diff <= 5 else (100, 0)) if live1 > live2 else (((1, 99) if diff <= 5 else (0, 100)) if live2 > live1 else (50, 50))
        prob1 = 1.0 / (1.0 + math.exp(-(proj1 - proj2) / (max(6.0, total_left * 2.8) / 1.7)))
        pct1 = max(1, min(99, int(round(prob1 * 100))))
        return pct1, 100 - pct1

    def fmt_rem(i, y):
        if i > 0 and y > 0:
            return f"{i} in play, {y} yet to play"
        return f"{i} in play" if i > 0 else (f"{y} yet to play" if y > 0 else "0 to play")

    matches_out = []
    for w_num, m1, m2, stage, leg in match_rows:
        r1 = eval_cache.get((m1, w_num))
        r2 = eval_cache.get((m2, w_num))
        div1 = str(teams_reg.get(m1.lower(), {}).get("league_key", "")).split(" ")[0]
        div2 = str(teams_reg.get(m2.lower(), {}).get("league_key", "")).split(" ")[0]

        gw_epl_fixes = [f for f in all_fixtures if f.get("event") == w_num]
        gw_fin = all(f.get("finished", False) for f in gw_epl_fixes) if gw_epl_fixes else False
        is_fin = gw_fin and (r1["in_play"] + r1["ytp"] + r2["in_play"] + r2["ytp"] == 0) and (r1["score"] > 0 or r2["score"] > 0)

        pr1, pr2 = calc_win_prob(r1["score"], r1["proj"], r1["in_play"] + r1["ytp"], r2["score"], r2["proj"], r2["in_play"] + r2["ytp"], is_fin)
        stage_tag = f"{stage} {leg}".strip()

        matches_out.append({
            "gw": w_num,
            "stage": stage_tag,
            "m1": m1, "div1": div1, "s1": r1["score"], "p1": r1["proj"], "r1": fmt_rem(r1["in_play"], r1["ytp"]), "pr1": pr1, "b1": r1["bench_pts"], "opt1": r1["opt"],
            "m2": m2, "div2": div2, "s2": r2["score"], "p2": r2["proj"], "r2": fmt_rem(r2["in_play"], r2["ytp"]), "pr2": pr2, "b2": r2["bench_pts"], "opt2": r2["opt"],
            "is_fin": is_fin,
            "spotlight": {
                "m1_meta": {"score": r1["score"], "bench": r1["bench_pts"], "opt": r1["opt"]},
                "m2_meta": {"score": r2["score"], "bench": r2["bench_pts"], "opt": r2["opt"]},
                "progression": make_progression_payload(m1, m2, r1["act"], r2["act"], gw_epl_fixes, team_map),
                "pitch_m1": make_pitch_payload(r1["act"], r1["inact"]),
                "pitch_m2": make_pitch_payload(r2["act"], r2["inact"]),
                "table_m1": make_table_payload(r1["s_recs"], r1["b_recs"]),
                "table_m2": make_table_payload(r2["s_recs"], r2["b_recs"])
            }
        })

    return {
        "exists": True,
        "gw": selected_gw,
        "default_gw": default_cup_gw,
        "all_cup_gws": all_cup_gws,
        "managers": all_managers,
        "selected_manager": mgr_clean if is_mgr_mode else "All",
        "matches": matches_out
    }

@ttl_cache(300)
def compute_cup_group_standings():
    cup_df = load_cup_matches_df()
    if cup_df is None or cup_df.empty:
        return []

    teams_reg = cached_32_teams_registry() or {}
    league_details, _ = cached_league_data(63)
    current_gw, _ = detect_current_gw(league_details)

    group_matches = cup_df[
        (cup_df["Week"] <= 20) &
        (cup_df["Week"] <= current_gw) &
        (cup_df["Stage"].astype(str).str.lower().str.contains("group"))
    ].copy()

    unique_aliases = set()
    for _, r in cup_df[(cup_df["Week"] <= 20) & (cup_df["Stage"].astype(str).str.lower().str.contains("group"))].iterrows():
        m1 = str(r.get("Team 1", "")).strip()
        m2 = str(r.get("Team 2", "")).strip()
        if m1 and m1.lower() != "nan": unique_aliases.add(m1)
        if m2 and m2.lower() != "nan": unique_aliases.add(m2)

    pairs = set()
    for _, r in group_matches.iterrows():
        m1 = str(r.get("Team 1", "")).strip()
        m2 = str(r.get("Team 2", "")).strip()
        w_num = safe_int(r.get("Week", 0))
        if m1 in unique_aliases and m2 in unique_aliases and w_num > 0:
            pairs.add((m1, w_num))
            pairs.add((m2, w_num))

    cached_32_teams_registry()
    for w_warm in {w for (_, w) in pairs}:
        cached_live_event(w_warm)

    score_cache = {}
    with ThreadPoolExecutor(max_workers=10) as ex:
        futures = {ex.submit(evaluate_cup_manager_gw, m, w): (m, w) for (m, w) in pairs}
        for fut in futures:
            k = futures[fut]
            try:
                res = fut.result()
                score_cache[k] = (res["score"], res["high_player"])
            except Exception:
                score_cache[k] = (0, 0)

    standings_dict = {
        m: {
            "Manager": m,
            "Division": str(teams_reg.get(m.lower(), {}).get("league_key", "")).split(" ")[0],
            "W": 0, "D": 0, "L": 0, "PF": 0, "Pts": 0, "High_Score": 0, "H2H": {}
        }
        for m in unique_aliases
    }

    for _, r in group_matches.iterrows():
        m1 = str(r.get("Team 1", "")).strip()
        m2 = str(r.get("Team 2", "")).strip()
        gw = safe_int(r.get("Week", 0))
        if m1 not in standings_dict or m2 not in standings_dict:
            continue

        s1, high1 = score_cache.get((m1, gw), (0, 0))
        s2, high2 = score_cache.get((m2, gw), (0, 0))
        if s1 == 0 and s2 == 0:
            continue

        standings_dict[m1]["PF"] += s1
        standings_dict[m2]["PF"] += s2
        standings_dict[m1]["High_Score"] = max(standings_dict[m1]["High_Score"], high1)
        standings_dict[m2]["High_Score"] = max(standings_dict[m2]["High_Score"], high2)

        if s1 > s2:
            standings_dict[m1]["W"] += 1
            standings_dict[m1]["Pts"] += 3
            standings_dict[m2]["L"] += 1
            standings_dict[m1]["H2H"][m2] = standings_dict[m1]["H2H"].get(m2, 0) + 3
        elif s2 > s1:
            standings_dict[m2]["W"] += 1
            standings_dict[m2]["Pts"] += 3
            standings_dict[m1]["L"] += 1
            standings_dict[m2]["H2H"][m1] = standings_dict[m2]["H2H"].get(m1, 0) + 3
        else:
            standings_dict[m1]["D"] += 1
            standings_dict[m1]["Pts"] += 1
            standings_dict[m2]["D"] += 1
            standings_dict[m2]["Pts"] += 1
            standings_dict[m1]["H2H"][m2] = standings_dict[m1]["H2H"].get(m2, 0) + 1
            standings_dict[m2]["H2H"][m1] = standings_dict[m2]["H2H"].get(m1, 0) + 1

    def sort_tiebreakers(a, b):
        if a["Pts"] != b["Pts"]:
            return b["Pts"] - a["Pts"]
        if a["PF"] != b["PF"]:
            return b["PF"] - a["PF"]
        h2h_a = a["H2H"].get(b["Manager"], 0)
        h2h_b = b["H2H"].get(a["Manager"], 0)
        if h2h_a != h2h_b:
            return h2h_b - h2h_a
        return b["High_Score"] - a["High_Score"]

    sorted_rows = sorted(list(standings_dict.values()), key=functools.cmp_to_key(sort_tiebreakers))
    display_table = []
    for rank, item in enumerate(sorted_rows, 1):
        short_zone = "🏆 Top 8" if rank <= 8 else ("⚔️ 9 - 24" if rank <= 24 else "🪣 25 - 32")
        display_table.append({
            "pos": rank,
            "zone": short_zone,
            "manager": item["Manager"],
            "div": item["Division"],
            "w": item["W"],
            "d": item["D"],
            "l": item["L"],
            "pf": item["PF"],
            "pts": item["Pts"],
            "best_xi": item["High_Score"]
        })
    return display_table

@app.get("/api/cup_standings")
def get_cup_standings():
    rows = compute_cup_group_standings()
    return {"rows": rows}

# ==========================================
# 12. BET HECTOR (PEER TO PEER WAGERS & HBX)
# ==========================================
bet_hector_file = base_dir / "bet_hector.json"
_BET_HECTOR_LOCK = None
_BET_HECTOR_MEM_CACHE = None
ACCA_MULTIPLIERS = {2: 2, 3: 4, 4: 7}
AUTO_GW_BET_TYPES = ("gw_score", "gw_goals", "gw_assists", "gw_cs", "acca")

def _get_bet_lock():
    global _BET_HECTOR_LOCK
    import threading
    if _BET_HECTOR_LOCK is None:
        _BET_HECTOR_LOCK = threading.Lock()
    return _BET_HECTOR_LOCK

def get_all_32_manager_aliases():
    return sorted([k for k in MANAGER_LEAGUES.keys() if k.lower() != "admin"], key=lambda x: x.lower())

_BET_HECTOR_LAST_SYNC = 0.0

def load_bet_hector_state():
    global _BET_HECTOR_MEM_CACHE, _BET_HECTOR_LAST_SYNC
    now = time.time()
    if isinstance(_BET_HECTOR_MEM_CACHE, dict) and (now - _BET_HECTOR_LAST_SYNC < 25.0):
        return json.loads(json.dumps(_BET_HECTOR_MEM_CACHE))

    upstash_url = os.getenv("UPSTASH_URL")
    upstash_token = os.getenv("UPSTASH_TOKEN")
    data = None
    upstash_network_err = False

    if upstash_url and upstash_token:
        clean_url = upstash_url.rstrip("/")
        try:
            headers = {"Authorization": f"Bearer {upstash_token}"}
            r = requests.get(f"{clean_url}/get/cdp_bet_hector_v1", headers=headers, timeout=5)
            if r.status_code == 200:
                res_str = r.json().get("result")
                if res_str:
                    data = json.loads(res_str)
            else:
                upstash_network_err = True
        except Exception:
            upstash_network_err = True

    if not isinstance(data, dict) and _BET_HECTOR_MEM_CACHE is not None:
        data = json.loads(json.dumps(_BET_HECTOR_MEM_CACHE))

    if not isinstance(data, dict) and bet_hector_file.exists():
        try:
            with open(bet_hector_file, "r", encoding="utf-8") as bf:
                data = json.load(bf)
        except Exception:
            data = None

    if not isinstance(data, dict):
        if upstash_network_err:
            raise RuntimeError("Temporary Upstash connection error — aborting to protect HBX balances.")
        data = {"balances": {}, "bets": []}

    balances = data.get("balances") if isinstance(data.get("balances"), dict) else {}
    for mgr in get_all_32_manager_aliases():
        if mgr not in balances:
            balances[mgr] = 1000
    data["balances"] = balances
    if not isinstance(data.get("bets"), list):
        data["bets"] = []

    _BET_HECTOR_MEM_CACHE = json.loads(json.dumps(data))
    _BET_HECTOR_LAST_SYNC = now
    return data

def save_bet_hector_state(state):
    global _BET_HECTOR_MEM_CACHE, _BET_HECTOR_LAST_SYNC
    _BET_HECTOR_MEM_CACHE = json.loads(json.dumps(state))
    _BET_HECTOR_LAST_SYNC = time.time()
    upstash_set_json("cdp_bet_hector_v1", state)
    try:
        with open(bet_hector_file, "w", encoding="utf-8") as bf:
            json.dump(state, bf, indent=2, ensure_ascii=False)
    except Exception:
        pass

def get_locked_hbx(state, alias: str):
    clean = str(alias).strip().lower()
    locked = 0
    for b in state.get("bets", []):
        st = str(b.get("status", ""))
        stake = safe_int(b.get("hbx_stake", 0))
        liab = safe_int(b.get("bookie_liability", stake))
        if stake <= 0:
            continue
        if st == "Pending" and str(b.get("proposer", "")).strip().lower() == clean:
            locked += stake
        elif st == "Active":
            if str(b.get("proposer", "")).strip().lower() == clean:
                locked += stake
            elif str(b.get("opponent", "")).strip().lower() == clean:
                locked += liab
    return locked

def get_available_hbx(state, alias: str):
    bal_map = state.get("balances", {})
    clean = str(alias).strip().lower()
    actual_key = next((k for k in bal_map.keys() if k.lower() == clean), alias)
    bal = safe_int(bal_map.get(actual_key, 1000))
    return max(0, bal - get_locked_hbx(state, actual_key))

def settle_single_bet(state, bet, winner_alias: str, resolution_note: str):
    bal_map = state.get("balances", {})
    prop = str(bet.get("proposer", "")).strip()
    opp = str(bet.get("opponent", "")).strip()
    stake = safe_int(bet.get("hbx_stake", 0))
    b_liab = bet.get("bookie_liability")
    liab = safe_int(b_liab if b_liab is not None else stake)

    if winner_alias == "Push":
        bet["status"] = "Settled"
        bet["winner"] = "Push"
        bet["loser"] = ""
        bet["payout_hbx"] = 0
        bet["resolution_note"] = resolution_note
        bet["settled_at"] = datetime.now().strftime("%d %b, %H:%M")
        return

    if winner_alias.lower() == prop.lower():
        loser_alias = opp
        payout = liab
    else:
        loser_alias = prop
        payout = stake

    if payout > 0:
        bal_map[winner_alias] = safe_int(bal_map.get(winner_alias, 1000)) + payout
        bal_map[loser_alias] = max(0, safe_int(bal_map.get(loser_alias, 1000)) - payout)

    bet["status"] = "Settled"
    bet["winner"] = winner_alias
    bet["loser"] = loser_alias
    bet["payout_hbx"] = payout
    bet["resolution_note"] = resolution_note
    bet["settled_at"] = datetime.now().strftime("%d %b, %H:%M")
    if str(bet.get("custom_stake", "")).strip():
        bet["forfeit_paid"] = False

def evaluate_bet_hector_settlements():
    lock = _get_bet_lock()
    if not lock.acquire(blocking=False):
        return
    try:
        state = load_bet_hector_state()
        bets = state.get("bets", [])
        if not bets:
            return

        static_data = cached_fpl_static() or {}
        league_details, _ = cached_league_data(63)
        current_gw, _ = detect_current_gw(league_details)
        all_fixtures = cached_all_fixtures() or []

        events_list = static_data.get("events", [])
        if isinstance(events_list, dict):
            events_list = events_list.get("data", [])
        target_ev = next((ev for ev in events_list if ev.get("id") == current_gw), None)
        lineup_iso = target_ev.get("deadline_time") if target_ev else None
        if not lineup_iso and all_fixtures:
            gw_fixes = [f for f in all_fixtures if f.get("event") == current_gw and f.get("kickoff_time")]
            if gw_fixes:
                earliest_ko = sorted(gw_fixes, key=lambda x: x.get("kickoff_time"))[0].get("kickoff_time")
                try:
                    lineup_iso = (pd.to_datetime(earliest_ko) - pd.Timedelta(minutes=90)).strftime("%Y-%m-%dT%H:%M:%SZ")
                except Exception:
                    pass

        gw_deadline_passed = False
        if lineup_iso:
            try:
                dl_dt = datetime.fromisoformat(str(lineup_iso).replace("Z", "+00:00"))
                if datetime.now(timezone.utc) >= dl_dt:
                    gw_deadline_passed = True
            except Exception:
                pass

        all_lg_matches = (league_details or {}).get("matches", [])
        finished_gws = {
            g for g in {m.get("event") for m in all_lg_matches if m.get("event")}
            if all(m.get("finished", False) for m in all_lg_matches if m.get("event") == g)
        }

        dirty = False
        push_notifications = []

        # 1. Auto expire unaccepted Pending GW bets whose deadline has passed
        for b in bets:
            if b.get("status") == "Pending" and b.get("bet_type") in AUTO_GW_BET_TYPES:
                b_gw = safe_int(b.get("gw", 0))
                if b_gw < current_gw or (b_gw == current_gw and gw_deadline_passed) or (b_gw in finished_gws):
                    b["status"] = "Expired"
                    b["resolution_note"] = f"Expired at GW {b_gw} deadline"
                    dirty = True

        # 2. Auto settle Active GW bets where the GW is officially finished
        active_auto_bets = [
            b for b in bets
            if b.get("status") == "Active"
            and b.get("bet_type") in AUTO_GW_BET_TYPES
            and safe_int(b.get("gw", 0)) in finished_gws
        ]

        if active_auto_bets:
            with ThreadPoolExecutor(max_workers=4) as l_ex:
                all_divs = list(l_ex.map(lambda lid: (lid, cached_league_data(lid)[0]), [63, 320, 378, 240]))

            mgr_gw_scores = {}
            for _, ld in all_divs:
                if not ld:
                    continue
                lentry_map = {e["id"]: e for e in ld.get("league_entries", [])}
                for m in ld.get("matches", []):
                    if not m.get("finished", False):
                        continue
                    ev = safe_int(m.get("event", 0))
                    e1 = lentry_map.get(m.get("league_entry_1"), {})
                    e2 = lentry_map.get(m.get("league_entry_2"), {})
                    a1 = engine.get_manager_alias(e1.get("player_first_name", ""), e1.get("player_last_name", "")).lower()
                    a2 = engine.get_manager_alias(e2.get("player_first_name", ""), e2.get("player_last_name", "")).lower()
                    mgr_gw_scores[(ev, a1)] = safe_int(m.get("league_entry_1_points", 0))
                    mgr_gw_scores[(ev, a2)] = safe_int(m.get("league_entry_2_points", 0))

            # Precompute GACS lookup across all 4 divisions if any GACS bets need settling
            gacs_needed_gws = {
                safe_int(b.get("gw", 0))
                for b in active_auto_bets
                if b.get("bet_type") in ("gw_goals", "gw_assists", "gw_cs")
            }
            mgr_gw_gacs = {}
            for g_num in gacs_needed_gws:
                for lid in [63, 320, 378, 240]:
                    for r in (compute_gacs_for_gw(lid, g_num) or []):
                        mgr_gw_gacs[(g_num, str(r.get("manager", "")).strip().lower())] = r

            for b in active_auto_bets:
                b_gw = safe_int(b.get("gw", 0))
                prop = str(b.get("proposer", "")).strip()
                opp = str(b.get("opponent", "")).strip()
                c_stake = str(b.get("custom_stake", "")).strip()
                b_type = str(b.get("bet_type", ""))

                if b_type == "gw_score":
                    s_prop = mgr_gw_scores.get((b_gw, prop.lower()))
                    s_opp = mgr_gw_scores.get((b_gw, opp.lower()))
                    if s_prop is None or s_opp is None:
                        continue
                    score_note = f"GW {b_gw} Score: {prop} ({s_prop} pts) vs {opp} ({s_opp} pts)"
                    if s_prop > s_opp:
                        settle_single_bet(state, b, prop, score_note)
                    elif s_opp > s_prop:
                        settle_single_bet(state, b, opp, score_note)
                    else:
                        settle_single_bet(state, b, "Push", f"{score_note} (Tie / Push)")
                    dirty = True

                elif b_type in ("gw_goals", "gw_assists", "gw_cs"):
                    g_prop = mgr_gw_gacs.get((b_gw, prop.lower()))
                    g_opp = mgr_gw_gacs.get((b_gw, opp.lower()))
                    if not g_prop or not g_opp:
                        continue
                    stat_map = {
                        "gw_goals": ("goals", "Goals ⚽"),
                        "gw_assists": ("assists", "Assists 🎯"),
                        "gw_cs": ("cs", "Clean Sheets 🛡️")
                    }
                    stat_key, stat_label = stat_map[b_type]
                    v_prop = safe_int(g_prop.get(stat_key, 0))
                    v_opp = safe_int(g_opp.get(stat_key, 0))
                    stat_note = f"GW {b_gw} {stat_label}: {prop} ({v_prop}) vs {opp} ({v_opp})"
                    if v_prop > v_opp:
                        settle_single_bet(state, b, prop, stat_note)
                    elif v_opp > v_prop:
                        settle_single_bet(state, b, opp, stat_note)
                    else:
                        settle_single_bet(state, b, "Push", f"{stat_note} (Tie / Push)")
                    dirty = True

                elif b_type == "acca":
                    legs = b.get("acca_legs") or []
                    if not legs:
                        continue
                    leg_notes = []
                    won_legs = 0
                    missing_scores = False
                    for leg in legs:
                        m1 = str(leg.get("m1", "")).strip()
                        m2 = str(leg.get("m2", "")).strip()
                        pick = str(leg.get("pick", "")).strip()
                        s1 = mgr_gw_scores.get((b_gw, m1.lower()))
                        s2 = mgr_gw_scores.get((b_gw, m2.lower()))
                        if s1 is None or s2 is None:
                            missing_scores = True
                            break
                        other_s = s2 if pick.lower() == m1.lower() else s1
                        pick_s = s1 if pick.lower() == m1.lower() else s2
                        if pick_s > other_s:
                            won_legs += 1
                            leg_notes.append(f"✅ {pick} ({s1}-{s2})")
                        else:
                            leg_notes.append(f"❌ {pick} ({s1}-{s2})")
                    if missing_scores:
                        continue
                    acca_note = f"GW {b_gw} Acca ({won_legs}/{len(legs)} Won): " + ", ".join(leg_notes)
                    if won_legs == len(legs):
                        settle_single_bet(state, b, prop, acca_note)
                    else:
                        settle_single_bet(state, b, opp, acca_note)
                    dirty = True

                if b.get("status") == "Settled":
                    win_m = b.get("winner", "")
                    lose_m = b.get("loser", "")
                    payout_val = safe_int(b.get("payout_hbx", b.get("hbx_stake", 0)))
                    stake_lbl = []
                    if payout_val > 0: stake_lbl.append(f"{payout_val} HBX")
                    if c_stake: stake_lbl.append(c_stake)
                    s_txt = " + ".join(stake_lbl)
                    if win_m == "Push":
                        push_notifications.append((prop, f"🤝 Bet Hector Push (GW {b_gw})", f"{b.get('resolution_note')} | Stake refunded.", f"bh-settle-{b['id']}-p"))
                        push_notifications.append((opp, f"🤝 Bet Hector Push (GW {b_gw})", f"{b.get('resolution_note')} | Stake refunded.", f"bh-settle-{b['id']}-o"))
                    else:
                        push_notifications.append((win_m, f"🎰 Bet Hector WON! (+{s_txt})", f"You beat {lose_m}! {b.get('resolution_note')}", f"bh-settle-{b['id']}-w"))
                        push_notifications.append((lose_m, f"💸 Bet Hector LOST (-{s_txt})", f"You lost to {win_m}. {b.get('resolution_note')}", f"bh-settle-{b['id']}-l"))

        if dirty:
            save_bet_hector_state(state)

        if push_notifications:
            subs_registry = upstash_get_json("cdp_push_subs_v2", {})
            if subs_registry:
                dead_eps = set()
                for mgr_t, t_str, b_str, tag_str in push_notifications:
                    send_push_to_manager(subs_registry, mgr_t, t_str, b_str, tag=tag_str, dead_eps_out=dead_eps)
                if dead_eps:
                    prune_dead_endpoints(dead_eps)
    except Exception as e:
        print("Bet Hector settlement error:", e)
    finally:
        try:
            lock.release()
        except Exception:
            pass

def _bet_signature(b: dict):
    prop = str(b.get("proposer", "")).strip().lower()
    b_type = str(b.get("bet_type", "")).strip().lower()
    gw = safe_int(b.get("gw", 0))
    summary = str(b.get("summary", "")).strip().lower()
    if b_type == "acca":
        legs = b.get("acca_legs") or []
        legs_key = "|".join(sorted([
            f"{str(lg.get('m1','')).strip().lower()}-{str(lg.get('m2','')).strip().lower()}:{str(lg.get('pick','')).strip().lower()}"
            for lg in legs if isinstance(lg, dict)
        ]))
        return (prop, b_type, gw, legs_key or summary)
    opp = str(b.get("opponent", "")).strip().lower()
    return (prop, opp, b_type, gw, summary)

def deduplicate_bet_hector_bets(state: dict) -> bool:
    bets = state.get("bets", [])
    if not isinstance(bets, list) or not bets:
        return False

    locked_or_settled_sigs = set()
    for b in bets:
        if str(b.get("status", "")) in ("Active", "Settled"):
            locked_or_settled_sigs.add(_bet_signature(b))

    cleaned = []
    seen_pending_sigs = set()
    removed_any = False

    for b in bets:
        st = str(b.get("status", ""))
        sig = _bet_signature(b)
        if st == "Pending":
            if sig in locked_or_settled_sigs or sig in seen_pending_sigs:
                removed_any = True
                continue
            seen_pending_sigs.add(sig)
        cleaned.append(b)

    if removed_any:
        state["bets"] = cleaned
    return removed_any

def is_gw_betting_locked(gw_num: int, static_data=None, all_fixtures=None, current_gw=None):
    gw_int = safe_int(gw_num)
    if gw_int <= 0:
        return True
    if static_data is None:
        static_data = cached_fpl_static() or {}
    if all_fixtures is None:
        all_fixtures = cached_all_fixtures() or []
    if current_gw is not None and gw_int < safe_int(current_gw):
        return True

    events_raw = static_data.get("events", [])
    if isinstance(events_raw, dict):
        cur_ev = safe_int(events_raw.get("current", 0))
        if cur_ev > 0 and gw_int < cur_ev:
            return True
        events_list = events_raw.get("data", [])
    else:
        events_list = events_raw if isinstance(events_raw, list) else []

    gw_fixes = [f for f in all_fixtures if safe_int(f.get("event")) == gw_int]
    if gw_fixes and any(f.get("started", False) or f.get("finished", False) or f.get("finished_provisional", False) for f in gw_fixes):
        return True

    target_ev = next((ev for ev in events_list if safe_int(ev.get("id")) == gw_int), None)
    lineup_iso = target_ev.get("deadline_time") if isinstance(target_ev, dict) else None

    if not lineup_iso and gw_fixes:
        ko_fixes = [f for f in gw_fixes if f.get("kickoff_time")]
        if ko_fixes:
            earliest_ko = sorted(ko_fixes, key=lambda x: str(x.get("kickoff_time")))[0].get("kickoff_time")
            try:
                lineup_dt = pd.to_datetime(earliest_ko, utc=True) - pd.Timedelta(minutes=90)
                lineup_iso = lineup_dt.strftime("%Y-%m-%dT%H:%M:%SZ")
            except Exception:
                pass

    if lineup_iso:
        try:
            dl_dt = pd.to_datetime(lineup_iso, utc=True)
            if pd.Timestamp.now(tz="UTC") >= dl_dt:
                return True
        except Exception:
            pass

    return False

@app.get("/api/bet_hector")
def get_bet_hector(alias: str = ""):
    evaluate_bet_hector_settlements()
    clean_alias = str(alias).strip()
    if clean_alias.lower() == "admin":
        clean_alias = "Andy"

    static_data = cached_fpl_static() or {}
    all_fixtures = cached_all_fixtures() or []
    league_details, _ = cached_league_data(63)
    current_gw, all_events = detect_current_gw(league_details)

    lock = _get_bet_lock()
    with lock:
        state = load_bet_hector_state()
        dirty = deduplicate_bet_hector_bets(state)
        for b in state.get("bets", []):
            if b.get("status") == "Pending":
                b_gw = safe_int(b.get("gw", 0))
                if b_gw > 0 and is_gw_betting_locked(b_gw, static_data, all_fixtures, current_gw):
                    b["status"] = "Expired"
                    b["resolution_note"] = f"Expired at GW {b_gw} lineup deadline"
                    dirty = True
        if dirty:
            save_bet_hector_state(state)

    # Strictly exclude any Gameweek whose lineup deadline has passed
    open_gws = [
        g for g in all_events
        if g >= current_gw and not is_gw_betting_locked(g, static_data, all_fixtures, current_gw)
    ]
    if not open_gws:
        open_gws = [min(38, current_gw + 1)]
    future_gws = open_gws[:4]

    # Build H2H matchup slates across all 4 divisions for the Acca Slip Builder
    gw_matchups = {}
    with ThreadPoolExecutor(max_workers=4) as l_ex:
        all_divs_meta = list(l_ex.map(lambda lid: (lid, cached_league_data(lid)[0]), [63, 320, 378, 240]))

    for g_num in future_gws:
        g_list = []
        for lid, ld_obj in all_divs_meta:
            if not ld_obj:
                continue
            div_short = LEAGUE_ID_TO_KEY.get(lid, "CDP").split(" ")[0]
            le_map = {
                e["id"]: engine.get_manager_alias(e.get("player_first_name", ""), e.get("player_last_name", ""))
                for e in ld_obj.get("league_entries", [])
            }
            for m in ld_obj.get("matches", []):
                if safe_int(m.get("event")) == g_num:
                    m1 = le_map.get(m.get("league_entry_1"), "Team 1")
                    m2 = le_map.get(m.get("league_entry_2"), "Team 2")
                    g_list.append({"div": div_short, "m1": m1, "m2": m2})
        gw_matchups[str(g_num)] = g_list

    balances = state.get("balances", {})
    bets = state.get("bets", [])

    mgr_records = {
        m: {"w": 0, "l": 0, "push": 0, "active": 0, "forfeits_owed": 0}
        for m in get_all_32_manager_aliases()
    }
    forfeits_list = []

    for b in bets:
        st = b.get("status", "")
        p_m = str(b.get("proposer", "")).strip()
        o_m = str(b.get("opponent", "")).strip()
        if st == "Active":
            if p_m in mgr_records: mgr_records[p_m]["active"] += 1
            if o_m in mgr_records: mgr_records[o_m]["active"] += 1
        elif st == "Settled":
            win_m = str(b.get("winner", "")).strip()
            lose_m = str(b.get("loser", "")).strip()
            if win_m == "Push":
                if p_m in mgr_records: mgr_records[p_m]["push"] += 1
                if o_m in mgr_records: mgr_records[o_m]["push"] += 1
            else:
                if win_m in mgr_records: mgr_records[win_m]["w"] += 1
                if lose_m in mgr_records: mgr_records[lose_m]["l"] += 1
                c_stake = str(b.get("custom_stake", "")).strip()
                if c_stake:
                    paid = bool(b.get("forfeit_paid", False))
                    if not paid and lose_m in mgr_records:
                        mgr_records[lose_m]["forfeits_owed"] += 1
                    forfeits_list.append({
                        "id": b.get("id"),
                        "gw": b.get("gw"),
                        "loser": lose_m,
                        "winner": win_m,
                        "custom_stake": c_stake,
                        "summary": b.get("summary", ""),
                        "settled_at": b.get("settled_at", ""),
                        "paid": paid
                    })

    leaderboard = []
    for m in get_all_32_manager_aliases():
        bal = safe_int(balances.get(m, 1000))
        locked = get_locked_hbx(state, m)
        avail = max(0, bal - locked)
        rec = mgr_records.get(m, {"w": 0, "l": 0, "push": 0, "active": 0, "forfeits_owed": 0})
        lid = MANAGER_LEAGUES.get(m, 63)
        div_short = LEAGUE_ID_TO_KEY.get(lid, "CDP").split(" ")[0]
        leaderboard.append({
            "manager": m,
            "div": div_short,
            "balance": bal,
            "available": avail,
            "locked": locked,
            "net": bal - 1000,
            "w": rec["w"],
            "l": rec["l"],
            "push": rec["push"],
            "active": rec["active"],
            "forfeits_owed": rec["forfeits_owed"]
        })

    leaderboard = sorted(leaderboard, key=lambda x: (-x["balance"], -x["w"], x["manager"].lower()))
    for idx, r in enumerate(leaderboard, 1):
        r["rank"] = idx

    my_bal = safe_int(balances.get(clean_alias, 1000))
    my_locked = get_locked_hbx(state, clean_alias)
    my_avail = max(0, my_bal - my_locked)

    managers_meta = [
        {"alias": m, "div": LEAGUE_ID_TO_KEY.get(MANAGER_LEAGUES.get(m, 63), "CDP").split(" ")[0], "available": get_available_hbx(state, m)}
        for m in get_all_32_manager_aliases()
    ]

    gw_fixes_now = [f for f in all_fixtures if safe_int(f.get("event")) == current_gw]
    gw_lg_matches = [m for m in (league_details or {}).get("matches", []) if safe_int(m.get("event")) == current_gw]
    fpl_gw_locked = bool(gw_lg_matches) and all(m.get("finished", False) for m in gw_lg_matches)
    gw_is_live = (
        bool(gw_fixes_now)
        and is_gw_betting_locked(current_gw, static_data, all_fixtures, current_gw)
        and not fpl_gw_locked
    )

    return {
        "current_gw": future_gws[0],
        "gw_is_live": gw_is_live,
        "future_gws": future_gws,
        "gw_matchups": gw_matchups,
        "active_alias": clean_alias,
        "my_balance": my_bal,
        "my_available": my_avail,
        "my_locked": my_locked,
        "managers": managers_meta,
        "leaderboard": leaderboard,
        "forfeits": list(reversed(forfeits_list)),
        "bets": list(reversed(bets[-120:]))
    }

@app.post("/api/bet_hector/propose")
async def propose_bet_hector(request: Request, background_tasks: BackgroundTasks):
    body = await request.json()
    proposer = str(body.get("proposer", "")).strip()
    if proposer.lower() == "admin":
        proposer = "Andy"
    opponent = str(body.get("opponent", "")).strip()
    bet_type = str(body.get("bet_type", "gw_score")).strip()
    gw = safe_int(body.get("gw", 0))
    hbx_stake = max(0, safe_int(body.get("hbx_stake", 0)))
    custom_stake = str(body.get("custom_stake", "")).strip()

    if not proposer or proposer not in MANAGER_LEAGUES:
        return {"status": "error", "message": "Invalid proposer identity."}

    if bet_type == "acca":
        opponent = "Open Bookie"
        if hbx_stake <= 0:
            return {"status": "error", "message": "Enter a Hectorbux (HBX) stake for your Acca slip."}
    else:
        if not opponent or opponent not in MANAGER_LEAGUES or opponent.lower() == proposer.lower():
            return {"status": "error", "message": "Select a valid rival manager to challenge."}
        if hbx_stake <= 0 and not custom_stake:
            return {"status": "error", "message": "Enter a Hectorbux (HBX) stake or custom terms (or both)."}

    static_data = cached_fpl_static() or {}
    all_fixtures = cached_all_fixtures() or []
    league_details, _ = cached_league_data(63)
    current_gw, _ = detect_current_gw(league_details)
    if gw <= 0:
        gw = current_gw + 1 if is_gw_betting_locked(current_gw, static_data, all_fixtures, current_gw) else current_gw

    # Strict lockout: no bet of any kind may be placed once the Gameweek lineup deadline has passed
    if is_gw_betting_locked(gw, static_data, all_fixtures, current_gw):
        return {"status": "error", "message": f"Gameweek {gw} lineup deadline has already passed. No bets can be placed for GW {gw}."}

    lock = _get_bet_lock()
    with lock:
        state = load_bet_hector_state()
        deduplicate_bet_hector_bets(state)

        my_avail = get_available_hbx(state, proposer)
        if hbx_stake > my_avail:
            return {"status": "error", "message": f"Insufficient available Hectorbux. You have {my_avail} HBX unencumbered."}
        if bet_type != "acca" and hbx_stake > 0:
            opp_avail = get_available_hbx(state, opponent)
            if hbx_stake > opp_avail:
                return {"status": "error", "message": f"{opponent} only has {opp_avail} available HBX to cover this stake."}

        acca_legs = []
        odds_mult = 1
        bookie_liability = hbx_stake

        if bet_type == "gw_score":
            summary = f"⚔️ GW {gw} Score Shootout: {proposer} to outscore {opponent}"
        elif bet_type == "gw_goals":
            summary = f"⚽ GW {gw} Most Goals (Starting XI): {proposer} vs {opponent}"
        elif bet_type == "gw_assists":
            summary = f"🎯 GW {gw} Most Assists (Starting XI): {proposer} vs {opponent}"
        elif bet_type == "gw_cs":
            summary = f"🛡️ GW {gw} Most Clean Sheets (GKP & DEF Only): {proposer} vs {opponent}"
        elif bet_type == "acca":
            raw_legs = body.get("acca_legs") or []
            if not isinstance(raw_legs, list) or not (2 <= len(raw_legs) <= 4):
                return {"status": "error", "message": "Select 2, 3 or 4 match winners for your Acca slip."}
            seen_matches = set()
            leg_labels = []
            for lg in raw_legs:
                div_s = str(lg.get("div", "CDP")).strip()
                m1 = str(lg.get("m1", "")).strip()
                m2 = str(lg.get("m2", "")).strip()
                pick = str(lg.get("pick", "")).strip()
                m_key = f"{m1.lower()}_{m2.lower()}"
                if not m1 or not m2 or pick not in (m1, m2) or m_key in seen_matches:
                    return {"status": "error", "message": "Invalid or duplicate matchup in Acca slip."}
                seen_matches.add(m_key)
                other_m = m2 if pick == m1 else m1
                acca_legs.append({"div": div_s, "m1": m1, "m2": m2, "pick": pick})
                leg_labels.append(f"{pick} (vs {other_m})")

            odds_mult = ACCA_MULTIPLIERS.get(len(acca_legs), 2)
            bookie_liability = hbx_stake * odds_mult
            fold_name = {2: "Double", 3: "Treble", 4: "Fourfold"}.get(len(acca_legs), f"{len(acca_legs)}-Fold")
            summary = f"🎟️ GW {gw} {fold_name} ({odds_mult}x Odds): " + " • ".join(leg_labels)
        else:
            custom_desc = str(body.get("custom_desc", "")).strip()
            if not custom_desc:
                return {"status": "error", "message": "Enter the custom proposition terms."}
            summary = f"🗣️ GW {gw} Prop Callout: {custom_desc}"

        bet_id = f"bh-{int(time.time() * 1000)}"
        new_bet = {
            "id": bet_id,
            "proposer": proposer,
            "opponent": opponent,
            "bet_type": bet_type,
            "gw": gw,
            "summary": summary,
            "acca_legs": acca_legs,
            "odds_mult": odds_mult,
            "hbx_stake": hbx_stake,
            "bookie_liability": bookie_liability,
            "custom_stake": custom_stake,
            "status": "Pending",
            "winner": "",
            "loser": "",
            "payout_hbx": 0,
            "resolution_note": "",
            "created_at": datetime.now().strftime("%d %b, %H:%M")
        }

        # Block duplicate bets: the exact same bet can only be placed once
        new_sig = _bet_signature(new_bet)
        for existing_b in state.get("bets", []):
            if str(existing_b.get("status", "")) in ("Pending", "Active") and _bet_signature(existing_b) == new_sig:
                return {"status": "error", "message": "You have already placed this exact wager (it is currently Open or Locked In)."}

        state["bets"].append(new_bet)
        save_bet_hector_state(state)

    def _notify_bet_challenge():
        subs_registry = upstash_get_json("cdp_push_subs_v2", {})
        if not subs_registry:
            return
        if bet_type == "acca":
            broadcast_push_to_all(
                subs_registry,
                f"🎟️ New GW {gw} Acca on Bet Hector ({proposer})",
                f"{summary} | {proposer} stakes {hbx_stake} HBX to win {bookie_liability} HBX. Who wants to play Bookie?",
                tag=bet_id
            )
        else:
            stake_parts = []
            if hbx_stake > 0: stake_parts.append(f"{hbx_stake} HBX")
            if custom_stake: stake_parts.append(custom_stake)
            s_txt = " + ".join(stake_parts)
            send_push_to_manager(
                subs_registry,
                opponent,
                f"🎰 Bet Hector Challenge from {proposer} (GW {gw})!",
                f"{summary} | Stake: {s_txt}. Open Bet Hector to Accept or Reject!",
                tag=bet_id
            )

    background_tasks.add_task(_notify_bet_challenge)
    return {"status": "ok", "bet": new_bet}

@app.post("/api/bet_hector/respond")
async def respond_bet_hector(request: Request, background_tasks: BackgroundTasks):
    body = await request.json()
    bet_id = str(body.get("id", "")).strip()
    action = str(body.get("action", "")).strip().lower()
    actor = str(body.get("alias", "")).strip()
    if actor.lower() == "admin":
        actor = "Andy"

    static_data = cached_fpl_static() or {}
    all_fixtures = cached_all_fixtures() or []
    league_details, _ = cached_league_data(63)
    current_gw, _ = detect_current_gw(league_details)

    lock = _get_bet_lock()
    with lock:
        state = load_bet_hector_state()
        target = next((b for b in state.get("bets", []) if str(b.get("id")) == bet_id), None)
        if not target:
            return {"status": "error", "message": "Wager not found."}
        if target.get("status") != "Pending":
            return {"status": "error", "message": f"This wager is already {target.get('status')}."}

        proposer = str(target.get("proposer", "")).strip()
        opp = str(target.get("opponent", "")).strip()
        stake = safe_int(target.get("hbx_stake", 0))
        liab = safe_int(target.get("bookie_liability", stake))
        b_gw = safe_int(target.get("gw", 0))
        is_open_acca = (opp == "Open Bookie" or target.get("bet_type") == "acca")

        if action == "withdraw":
            if actor.lower() != proposer.lower():
                return {"status": "error", "message": "Only the proposer can withdraw this bet."}
            target["status"] = "Withdrawn"
            save_bet_hector_state(state)
            return {"status": "ok"}

        if action == "reject":
            if is_open_acca or actor.lower() != opp.lower():
                return {"status": "error", "message": "Only a directly challenged opponent can reject this bet."}
            target["status"] = "Rejected"
            save_bet_hector_state(state)
        elif action == "accept":
            if actor.lower() == proposer.lower():
                return {"status": "error", "message": "You cannot accept your own wager."}
            if not is_open_acca and actor.lower() != opp.lower():
                return {"status": "error", "message": f"This wager is reserved for {opp}."}

            if b_gw > 0 and is_gw_betting_locked(b_gw, static_data, all_fixtures, current_gw):
                target["status"] = "Expired"
                target["resolution_note"] = f"Expired at GW {b_gw} lineup deadline"
                save_bet_hector_state(state)
                return {"status": "error", "message": f"GW {b_gw} lineup deadline has already passed. Wager expired."}

            actor_avail = get_available_hbx(state, actor)
            if liab > actor_avail:
                return {"status": "error", "message": f"You need {liab} available HBX to cover this bet (you have {actor_avail} HBX)."}

            target["opponent"] = actor
            target["status"] = "Active"
            target["accepted_at"] = datetime.now().strftime("%d %b, %H:%M")

            # Immediately purge any duplicate Pending copies of this accepted bet
            deduplicate_bet_hector_bets(state)
            save_bet_hector_state(state)
        else:
            return {"status": "error", "message": "Invalid action."}

    # Immediately dispatch push notification to the proposer so they are alerted when their bet is accepted
    try:
        subs_registry = upstash_get_json("cdp_push_subs_v2", {})
        if subs_registry:
            unique_push_tag = f"bh-resp-{int(time.time() * 1000)}"
            if action == "accept":
                if target.get("bet_type") == "acca":
                    send_push_to_manager(
                        subs_registry,
                        proposer,
                        f"🎟️ Acca Accepted! {actor} is Your Bookie",
                        f"{actor} laid {liab} HBX against your {stake} HBX Acca! {target.get('summary')}",
                        tag=unique_push_tag
                    )
                else:
                    stake_parts = []
                    if stake > 0: stake_parts.append(f"{stake} HBX")
                    if target.get("custom_stake"): stake_parts.append(str(target.get("custom_stake")))
                    s_txt = " + ".join(stake_parts)
                    send_push_to_manager(
                        subs_registry,
                        proposer,
                        f"🎰 Bet Accepted by {actor}!",
                        f"{actor} accepted your wager: {target.get('summary')} | Stake: {s_txt}",
                        tag=unique_push_tag
                    )
            elif action == "reject":
                send_push_to_manager(
                    subs_registry,
                    proposer,
                    f"❌ Bet Declined by {actor}",
                    f"{actor} turned down: {target.get('summary')}",
                    tag=unique_push_tag
                )
    except Exception as e:
        print("Bet response push error:", e)

    return {"status": "ok"}

@app.post("/api/bet_hector/settle")
async def manual_settle_bet_hector(request: Request, background_tasks: BackgroundTasks):
    body = await request.json()
    bet_id = str(body.get("id", "")).strip()
    winner = str(body.get("winner", "")).strip()
    actor = str(body.get("alias", "")).strip()
    action = str(body.get("action", "settle")).strip().lower()
    is_admin = (actor.lower() in ("admin", "andy"))
    clean_actor = "Andy" if actor.lower() == "admin" else actor

    lock = _get_bet_lock()
    with lock:
        state = load_bet_hector_state()
        target = next((b for b in state.get("bets", []) if str(b.get("id")) == bet_id), None)
        if not target:
            return {"status": "error", "message": "Wager not found."}

        proposer = str(target.get("proposer", "")).strip()
        opp = str(target.get("opponent", "")).strip()
        if not is_admin and clean_actor.lower() not in (proposer.lower(), opp.lower()):
            return {"status": "error", "message": "Only the two participants or The Commissar can settle this wager."}

        if action == "mark_paid":
            target["forfeit_paid"] = True
            save_bet_hector_state(state)
            return {"status": "ok"}

        if target.get("status") != "Active":
            return {"status": "error", "message": "Only Active bets can be settled."}

        if winner != "Push" and winner.lower() not in (proposer.lower(), opp.lower()):
            return {"status": "error", "message": "Invalid winner selection."}

        actual_winner = "Push" if winner == "Push" else (proposer if winner.lower() == proposer.lower() else opp)
        note_str = f"Settled by {clean_actor}"
        settle_single_bet(state, target, actual_winner, note_str)
        save_bet_hector_state(state)

    def _notify_manual_settle():
        subs_registry = upstash_get_json("cdp_push_subs_v2", {})
        if not subs_registry:
            return
        payout_val = safe_int(target.get("payout_hbx", target.get("hbx_stake", 0)))
        stake_parts = []
        if payout_val > 0:
            stake_parts.append(f"{payout_val} HBX")
        if target.get("custom_stake"):
            stake_parts.append(str(target.get("custom_stake")))
        s_txt = " + ".join(stake_parts)
        win_m = target.get("winner", "")
        lose_m = target.get("loser", "")
        if win_m == "Push":
            for m_target in (proposer, opp):
                send_push_to_manager(subs_registry, m_target, "🤝 Bet Hector Settled as Push", f"{target.get('summary')} | Stake refunded.", tag=f"bh-mset-{bet_id}-{m_target}")
        else:
            send_push_to_manager(subs_registry, win_m, f"🎰 Bet Hector WON! (+{s_txt})", f"You beat {lose_m}! {target.get('summary')}", tag=f"bh-mset-{bet_id}-w")
            send_push_to_manager(subs_registry, lose_m, f"💸 Bet Hector LOST (-{s_txt})", f"Won by {win_m}: {target.get('summary')}", tag=f"bh-mset-{bet_id}-l")

    background_tasks.add_task(_notify_manual_settle)
    return {"status": "ok"}

# ==========================================
# PUSH NOTIFICATIONS & LIVE EVENT ENGINE
# ==========================================
# ==========================================
# PUSH NOTIFICATIONS & LIVE EVENT ENGINE
# ==========================================
def upstash_get_json(key: str, default_val):
    upstash_url = os.getenv("UPSTASH_URL")
    upstash_token = os.getenv("UPSTASH_TOKEN")
    if not (upstash_url and upstash_token):
        return default_val
    clean_url = upstash_url.rstrip("/")
    try:
        headers = {"Authorization": f"Bearer {upstash_token}"}
        r = requests.get(f"{clean_url}/get/{key}", headers=headers, timeout=6)
        if r.status_code == 200:
            res_str = r.json().get("result")
            if res_str:
                return json.loads(res_str)
    except Exception:
        pass
    return default_val

def upstash_set_json(key: str, val):
    upstash_url = os.getenv("UPSTASH_URL")
    upstash_token = os.getenv("UPSTASH_TOKEN")
    if not (upstash_url and upstash_token):
        return
    clean_url = upstash_url.rstrip("/")
    try:
        headers = {"Authorization": f"Bearer {upstash_token}"}
        requests.post(f"{clean_url}/set/{key}", data=json.dumps(val), headers=headers, timeout=6)
    except Exception:
        pass

LAST_PUSH_LOGS = []
_SUBS_LOCK = None
_PUSH_SCAN_LOCK = None
_AUTO_LOOP_STARTED = False

def _get_subs_lock():
    global _SUBS_LOCK
    import threading
    if _SUBS_LOCK is None:
        _SUBS_LOCK = threading.Lock()
    return _SUBS_LOCK

def prune_dead_endpoints(dead_eps: set):
    if not dead_eps:
        return
    lock = _get_subs_lock()
    with lock:
        latest_reg = upstash_get_json("cdp_push_subs_v2", {})
        if not isinstance(latest_reg, dict):
            return
        changed = False
        for k, dev_list in list(latest_reg.items()):
            if isinstance(dev_list, dict):
                dev_list = [dev_list]
            kept = [s for s in dev_list if isinstance(s, dict) and s.get("endpoint") not in dead_eps]
            if len(kept) != len(dev_list):
                latest_reg[k] = kept
                changed = True
        if changed:
            upstash_set_json("cdp_push_subs_v2", latest_reg)

def _resolve_push_url(tag: str) -> str:
    t = str(tag or "").strip().lower()
    if t.startswith("bh-gwlock-"):
        parts = t.split("-")
        for p in parts:
            if p.isdigit():
                return f"/#hector_gw_{p}"
        return "/#hector_active"
    if t.startswith("bh-acc-") or t.startswith("bh-resp-"):
        return "/#hector_active"
    if t.startswith("bh-settle-") or t.startswith("bh-mset-"):
        return "/#hector_settled"
    if t.startswith("bh-"):
        return "/#hector"
    if t.startswith("tr-"):
        return "/#trade_offers"
    if t.startswith("trade-"):
        return "/#trade"
    if t.startswith("wres-"):
        return "/#players_waivers"
    if t.startswith("waiver-"):
        return "/#players"
    if t.startswith("lineup-1h"):
        return "/#squad"
    if t.startswith("ev-cup-"):
        return "/#cup"
    if t.startswith("ev-") or t.startswith("gw-locked-") or t.startswith("lineup-passed"):
        return "/#scores"
    return "/#home"

def send_push_to_manager(subs_registry: dict, alias: str, title: str, body: str, tag: str = "cdp-alert", dead_eps_out: set = None):
    if not isinstance(subs_registry, dict):
        return 0

    clean_target = str(alias).strip().lower()
    target_keys = [k for k in subs_registry.keys() if k.lower() == clean_target]
    if clean_target == "andy":
        target_keys.extend([k for k in subs_registry.keys() if k.lower() == "admin" and k not in target_keys])

    if not target_keys:
        LAST_PUSH_LOGS.append(f"{datetime.now().strftime('%H:%M:%S')} | SKIP {alias}: Not registered in Upstash")
        return 0

    target_url = _resolve_push_url(tag)
    payload = json.dumps({"title": title, "body": body, "tag": tag, "url": target_url})
    sent = 0
    seen_endpoints = set()
    local_dead = set()

    for matched_key in target_keys:
        mgr_subs = subs_registry.get(matched_key, [])
        if isinstance(mgr_subs, dict):
            mgr_subs = [mgr_subs]
        if not mgr_subs:
            continue

        for sub in mgr_subs:
            if not isinstance(sub, dict):
                continue
            ep = sub.get("endpoint", "")
            if not ep or ep in seen_endpoints:
                continue
            seen_endpoints.add(ep)
            for attempt in range(2):
                try:
                    fresh_claims = {"sub": "mailto:commissar@cdp.com"}
                    webpush(
                        subscription_info=sub,
                        data=payload,
                        vapid_private_key=VAPID_PRIVATE_KEY,
                        vapid_claims=fresh_claims,
                        ttl=43200,
                        headers={"Urgency": "high", "Topic": tag[:32]},
                        timeout=10
                    )
                    sent += 1
                    LAST_PUSH_LOGS.append(f"{datetime.now().strftime('%H:%M:%S')} | ✅ SENT to {matched_key}: {title}")
                    break
                except Exception as e:
                    err_str = str(e)
                    if "410" in err_str or "404" in err_str:
                        local_dead.add(ep)
                        LAST_PUSH_LOGS.append(f"{datetime.now().strftime('%H:%M:%S')} | 🗑️ PRUNED expired device for {matched_key}")
                        break
                    if attempt == 0:
                        time.sleep(0.8)
                        continue
                    LAST_PUSH_LOGS.append(f"{datetime.now().strftime('%H:%M:%S')} | ❌ ERR {matched_key}: {err_str[:90]}")

    if local_dead:
        if dead_eps_out is not None:
            dead_eps_out.update(local_dead)
        else:
            prune_dead_endpoints(local_dead)

    del LAST_PUSH_LOGS[:-50]
    return sent

@app.get("/api/push_ack")
def push_ack(status: str = "displayed", tag: str = "", title: str = "", err: str = ""):
    if status == "displayed":
        LAST_PUSH_LOGS.append(f"{datetime.now().strftime('%H:%M:%S')} | 📱 HANDSET DISPLAYED ({tag}): {title}")
    else:
        LAST_PUSH_LOGS.append(f"{datetime.now().strftime('%H:%M:%S')} | ⚠️ HANDSET SW ERROR ({tag}): {err}")
    del LAST_PUSH_LOGS[:-60]
    return {"ok": True}

@app.get("/api/debug_push")
def debug_push_status():
    subs_registry = upstash_get_json("cdp_push_subs_v2", {})
    summary = {}
    if isinstance(subs_registry, dict):
        for mgr, dev_list in subs_registry.items():
            if isinstance(dev_list, dict):
                dev_list = [dev_list]
            endpoints = [f"{d.get('endpoint', '')[:35]}...{d.get('endpoint', '')[-8:]}" for d in dev_list if isinstance(d, dict)]
            summary[mgr] = {"devices": len(endpoints), "endpoints": endpoints}
    return {
        "registered_managers": summary,
        "recent_push_logs": LAST_PUSH_LOGS
    }

def broadcast_push_to_all(subs_registry: dict, title: str, body: str, tag: str = "cdp-broadcast"):
    keys = list(subs_registry.keys())
    dead_eps = set()
    with ThreadPoolExecutor(max_workers=10) as ex:
        list(ex.map(lambda a: send_push_to_manager(subs_registry, a, title, body, tag=tag, dead_eps_out=dead_eps), keys))
    if dead_eps:
        prune_dead_endpoints(dead_eps)

@app.post("/api/save_subscription")
async def save_subscription(request: Request):
    body = await request.json()
    if "subscription" in body and "alias" in body:
        alias = str(body.get("alias") or "Andy").strip()
        sub_obj = body.get("subscription")
    else:
        alias = "Andy"
        sub_obj = body

    if not sub_obj or not isinstance(sub_obj, dict):
        return {"status": "invalid subscription"}

    upstash_url = os.getenv("UPSTASH_URL")
    upstash_token = os.getenv("UPSTASH_TOKEN")
    if not upstash_url or not upstash_token:
        return {"status": "DATABASE_MISSING"}

    lock = _get_subs_lock()
    with lock:
        subs_registry = upstash_get_json("cdp_push_subs_v2", {})
        if not isinstance(subs_registry, dict):
            subs_registry = {}

        save_keys = [alias]
        if alias.lower() == "admin":
            save_keys.append("Andy")

        endpoint = sub_obj.get("endpoint")
        changed = False
        for k in save_keys:
            existing = subs_registry.get(k, [])
            if isinstance(existing, dict):
                existing = [existing]
            already_last = (len(existing) > 0 and isinstance(existing[-1], dict) and existing[-1].get("endpoint") == endpoint)
            if not already_last:
                existing = [s for s in existing if isinstance(s, dict) and s.get("endpoint") != endpoint]
                existing.append(sub_obj)
                subs_registry[k] = existing[-3:]
                changed = True

        if changed:
            upstash_set_json("cdp_push_subs_v2", subs_registry)

    return {"status": f"saved subscription for {alias}"}

@app.post("/api/trigger_push")
def trigger_push(alias: str = "Andy"):
    subs_registry = upstash_get_json("cdp_push_subs_v2", {})
    dead_eps = set()
    count = send_push_to_manager(
        subs_registry,
        alias,
        f"🚨 CDP Command Center ({alias})",
        "Your live Goal, Assist, Save, Penalty, Own Goal, Clean Sheet & Deadline alerts are active!",
        tag=f"cdp-test-{int(time.time())}",
        dead_eps_out=dead_eps
    )
    if dead_eps:
        prune_dead_endpoints(dead_eps)
    if count == 0:
        return {"error": f"No active device registered for {alias}. Tap 'Sync Alerts on This Device' first."}
    return {"status": f"Sent test alert to {count} device(s) for {alias}!"}

def run_automated_push_checks():
    global _PUSH_SCAN_LOCK
    import threading
    if _PUSH_SCAN_LOCK is None:
        _PUSH_SCAN_LOCK = threading.Lock()
    if not _PUSH_SCAN_LOCK.acquire(blocking=False):
        return

    try:
        subs_registry = upstash_get_json("cdp_push_subs_v2", {})
        if not subs_registry or not isinstance(subs_registry, dict):
            return

        # 1. Check Waiver & Lineup Deadlines (Always look at next unstarted GW so pre-deadline alerts never miss)
        static_data = cached_fpl_static()
        league_details, _ = cached_league_data(63)
        all_fixtures = cached_all_fixtures() or []
        current_gw, _ = detect_current_gw(league_details)

        # 1B. Confirm Official Locked-In Results when FPL finishes a Gameweek & advances current_gw
        all_lg_matches = (league_details or {}).get("matches", [])
        finished_gws = sorted(list({m["event"] for m in all_lg_matches if m.get("finished", False)}))
        if finished_gws:
            locked_gw = finished_gws[-1]
            locked_gw_matches = [m for m in all_lg_matches if m.get("event") == locked_gw]
            if locked_gw_matches and all(m.get("finished", False) for m in locked_gw_matches):
                locked_state_key = f"cdp_push_state_gw_{locked_gw}"
                locked_state = upstash_get_json(locked_state_key, {})
                tracked_players = locked_state.get("players", {}) if isinstance(locked_state, dict) else {}
                was_tracked_live = any(k != "_seeded" for k in tracked_players.keys())

                if was_tracked_live and not locked_state.get("results_locked_sent", False):
                    locked_state["results_locked_sent"] = True
                    upstash_set_json(locked_state_key, locked_state)

                    for k in list(_MEMORY_CACHE.keys()):
                        if k[0] == "cached_league_data":
                            _MEMORY_CACHE.pop(k, None)

                    with ThreadPoolExecutor(max_workers=4) as l_ex:
                        locked_divs = list(l_ex.map(lambda lid: (lid, cached_league_data(lid)[0]), [63, 320, 378, 240]))

                    result_jobs = []
                    for lid, ld_fin in locked_divs:
                        if not ld_fin:
                            continue
                        div_short = LEAGUE_ID_TO_KEY.get(lid, "CDP").split(" ")[0]
                        entries = ld_fin.get("league_entries", [])
                        lentry_map = {e["id"]: e for e in entries}
                        div_matches = [m for m in ld_fin.get("matches", []) if m.get("event") == locked_gw]

                        for m in div_matches:
                            e1 = lentry_map.get(m["league_entry_1"], {})
                            e2 = lentry_map.get(m["league_entry_2"], {})
                            a1 = engine.get_manager_alias(e1.get("player_first_name", ""), e1.get("player_last_name", ""))
                            a2 = engine.get_manager_alias(e2.get("player_first_name", ""), e2.get("player_last_name", ""))
                            s1 = safe_int(m.get("league_entry_1_points", 0))
                            s2 = safe_int(m.get("league_entry_2_points", 0))

                            def queue_locked_result(mgr_me, mgr_opp, my_s, opp_s):
                                if my_s > opp_s:
                                    r_title = f"🏆 GW {locked_gw} Result Confirmed: VICTORY!"
                                    r_body = f"Final ({div_short}): {a1} {s1} - {s2} {a2} | You beat {mgr_opp} by {my_s - opp_s} pts (+3 pts)!"
                                elif my_s < opp_s:
                                    r_title = f"💀 GW {locked_gw} Result Confirmed: DEFEAT"
                                    r_body = f"Final ({div_short}): {a1} {s1} - {s2} {a2} | {mgr_opp} beat you by {opp_s - my_s} pts."
                                else:
                                    r_title = f"🤝 GW {locked_gw} Result Confirmed: DRAW"
                                    r_body = f"Final ({div_short}): {a1} {s1} - {s2} {a2} | Honours even with {mgr_opp} (+1 pt)."
                                result_jobs.append((mgr_me, r_title, r_body, f"gw-locked-{locked_gw}-{mgr_me}"))

                            queue_locked_result(a1, a2, s1, s2)
                            queue_locked_result(a2, a1, s2, s1)

                    if result_jobs:
                        dead_eps = set()
                        with ThreadPoolExecutor(max_workers=10) as r_ex:
                            list(r_ex.map(lambda job: send_push_to_manager(subs_registry, job[0], job[1], job[2], tag=job[3], dead_eps_out=dead_eps), result_jobs))
                        if dead_eps:
                            prune_dead_endpoints(dead_eps)

        evaluate_bet_hector_settlements()
        upcoming_fixes = [f for f in all_fixtures if not f.get("started", False) and f.get("kickoff_time") and safe_int(f.get("event", 0)) > 0]
        deadline_gw = min((safe_int(f.get("event")) for f in upcoming_fixes), default=current_gw)

        events_list = static_data.get("events", []) if static_data else []
        if isinstance(events_list, dict):
            events_list = events_list.get("data", [])
        target_ev = next((ev for ev in events_list if ev.get("id") == deadline_gw), None)
        lineup_iso = target_ev.get("deadline_time") if target_ev else None

        if not lineup_iso and all_fixtures:
            gw_fixes_ko = [f for f in all_fixtures if f.get("event") == deadline_gw and f.get("kickoff_time")]
            if gw_fixes_ko:
                earliest_ko = sorted(gw_fixes_ko, key=lambda x: x.get("kickoff_time"))[0].get("kickoff_time")
                try:
                    lineup_iso = (pd.to_datetime(earliest_ko) - pd.Timedelta(minutes=90)).strftime("%Y-%m-%dT%H:%M:%SZ")
                except Exception:
                    pass

        waiver_iso = ""
        if lineup_iso:
            try:
                waiver_iso = (pd.to_datetime(lineup_iso) - pd.Timedelta(hours=24)).strftime("%Y-%m-%dT%H:%M:%SZ")
            except Exception:
                waiver_iso = lineup_iso

        dl_state_key = f"cdp_push_state_gw_{deadline_gw}"
        dl_state = upstash_get_json(dl_state_key, {
            "waiver_1h_sent": False,
            "waiver_passed_sent": False,
            "lineup_1h_sent": False,
            "lineup_passed_sent": False,
            "players": {}
        })
        now_utc = datetime.now(timezone.utc)

        if waiver_iso:
            try:
                w_dt = datetime.fromisoformat(waiver_iso.replace("Z", "+00:00"))
                secs_left = (w_dt - now_utc).total_seconds()
                if not dl_state.get("waiver_1h_sent") and 0 < secs_left <= 3900:
                    dl_state["waiver_1h_sent"] = True
                    upstash_set_json(dl_state_key, dl_state)
                    broadcast_push_to_all(
                        subs_registry,
                        f"⚡ 1 Hour to Waiver Deadline (GW {deadline_gw})",
                        f"Gameweek {deadline_gw} waivers process in under an hour. Lock in your claims!",
                        tag=f"waiver-1h-gw{deadline_gw}"
                    )

                if not dl_state.get("waiver_passed_sent") and -3600 <= secs_left <= 0:
                    dl_state["waiver_passed_sent"] = True
                    upstash_set_json(dl_state_key, dl_state)
                    broadcast_push_to_all(
                        subs_registry,
                        f"🚨 Waiver Deadline Passed (GW {deadline_gw})",
                        f"Gameweek {deadline_gw} waivers are now locked and processing! Free agency is open.",
                        tag=f"waiver-passed-gw{deadline_gw}"
                    )

                if not dl_state.get("waiver_results_sent") and -43200 <= secs_left <= -60:
                    for k in list(_MEMORY_CACHE.keys()):
                        if k[0] == "fetch_draft_league_transactions":
                            _MEMORY_CACHE.pop(k, None)
                    cdp_tx = [
                        t for t in (fetch_draft_league_transactions(63) or [])
                        if safe_int(t.get("event")) == deadline_gw and str(t.get("kind", "")).lower() == "w"
                    ]
                    if cdp_tx:
                        dl_state["waiver_results_sent"] = True
                        upstash_set_json(dl_state_key, dl_state)
                        elem_map_w = {item["id"]: item.get("web_name", "Player") for item in (static_data or {}).get("elements", [])}
                        waiver_jobs = []
                        for lid in [63, 320, 378, 240]:
                            ld_w, _ = cached_league_data(lid)
                            div_tx = [
                                t for t in (fetch_draft_league_transactions(lid) or [])
                                if safe_int(t.get("event")) == deadline_gw and str(t.get("kind", "")).lower() == "w"
                            ]
                            if not ld_w or not div_tx:
                                continue
                            e_to_a = {}
                            for e_obj in ld_w.get("league_entries", []):
                                ma = engine.get_manager_alias(e_obj.get("player_first_name", ""), e_obj.get("player_last_name", ""))
                                if e_obj.get("entry_id"): e_to_a[safe_int(e_obj["entry_id"])] = ma
                                if e_obj.get("id"): e_to_a[safe_int(e_obj["id"])] = ma

                            winners_map = {
                                safe_int(t.get("element_in")): e_to_a.get(safe_int(t.get("entry")), "Manager")
                                for t in div_tx if str(t.get("result", "")).lower() == "a"
                            }
                            by_mgr = {}
                            for t in div_tx:
                                ma = e_to_a.get(safe_int(t.get("entry")))
                                if ma:
                                    by_mgr.setdefault(ma, []).append(t)

                            for ma, m_txs in by_mgr.items():
                                app_list, rej_list = [], []
                                for t in m_txs:
                                    pin = elem_map_w.get(safe_int(t.get("element_in")), "Player")
                                    pout = elem_map_w.get(safe_int(t.get("element_out")), "Player")
                                    if str(t.get("result", "")).lower() == "a":
                                        app_list.append(f"+{pin} (-{pout})")
                                    else:
                                        sniper = winners_map.get(safe_int(t.get("element_in")))
                                        rej_list.append(f"{pin} (sniped by {sniper})" if sniper else pin)
                                parts = []
                                if app_list: parts.append("✅ Signed: " + ", ".join(app_list))
                                if rej_list: parts.append("❌ Missed: " + ", ".join(rej_list))
                                if parts:
                                    waiver_jobs.append((ma, f"📋 GW {deadline_gw} Waiver Results ({ma})", " | ".join(parts), f"wres-gw{deadline_gw}-{ma}"))

                        if waiver_jobs:
                            dead_eps = set()
                            with ThreadPoolExecutor(max_workers=8) as w_ex:
                                list(w_ex.map(lambda j: send_push_to_manager(subs_registry, j[0], j[1], j[2], tag=j[3], dead_eps_out=dead_eps), waiver_jobs))
                            if dead_eps:
                                prune_dead_endpoints(dead_eps)
            except Exception:
                pass

        if lineup_iso:
            try:
                l_dt = datetime.fromisoformat(lineup_iso.replace("Z", "+00:00"))
                secs_left = (l_dt - now_utc).total_seconds()
                if not dl_state.get("lineup_1h_sent") and 0 < secs_left <= 3900:
                    dl_state["lineup_1h_sent"] = True
                    upstash_set_json(dl_state_key, dl_state)
                    broadcast_push_to_all(
                        subs_registry,
                        f"🔒 1 Hour to Lineup Lock (GW {deadline_gw})",
                        f"Gameweek {deadline_gw} lineups lock in under an hour. Set your starting XI and bench order!",
                        tag=f"lineup-1h-gw{deadline_gw}"
                    )

                if not dl_state.get("lineup_passed_sent") and -3600 <= secs_left <= 0:
                    dl_state["lineup_passed_sent"] = True
                    upstash_set_json(dl_state_key, dl_state)
                    broadcast_push_to_all(
                        subs_registry,
                        f"Gameweek {deadline_gw} Locked and Loaded 🔫",
                        f"Gameweek {deadline_gw} lineups are now locked! Head to the app to scout your opponent's starting XI.",
                        tag=f"lineup-passed-gw{deadline_gw}"
                    )

                    # Ping all managers with the GW Live Wagers count & deep link to Accepted Bets
                    try:
                        bh_state = load_bet_hector_state()
                        gw_active_bets = [
                            b for b in bh_state.get("bets", [])
                            if b.get("status") == "Active" and safe_int(b.get("gw", 0)) == deadline_gw
                        ]
                        total_live = len(gw_active_bets)
                        if total_live > 0:
                            bh_jobs = []
                            for reg_mgr in list(subs_registry.keys()):
                                clean_m = "andy" if reg_mgr.strip().lower() == "admin" else reg_mgr.strip().lower()
                                my_live = [
                                    b for b in gw_active_bets
                                    if str(b.get("proposer", "")).strip().lower() == clean_m
                                    or str(b.get("opponent", "")).strip().lower() == clean_m
                                ]
                                my_cnt = len(my_live)
                                if my_cnt > 0:
                                    b_title = f"🎰 GW {deadline_gw} Wagers Live: You Have {my_cnt} Accepted Bet{'s' if my_cnt != 1 else ''}!"
                                    b_body = f"You have {my_cnt} accepted wager{'s' if my_cnt != 1 else ''} in play ({total_live} live across the league). Tap to view your GW {deadline_gw} action!"
                                else:
                                    b_title = f"🎰 Bet Hector GW {deadline_gw}: {total_live} Live Wager{'s' if total_live != 1 else ''} Locked In!"
                                    b_body = f"You have 0 personal bets this week, with {total_live} accepted wager{'s' if total_live != 1 else ''} live across the league. Tap to view The Book!"
                                bh_jobs.append((reg_mgr, b_title, b_body, f"bh-gwlock-{deadline_gw}-{reg_mgr}"))

                            dead_eps = set()
                            with ThreadPoolExecutor(max_workers=8) as bh_ex:
                                list(bh_ex.map(lambda j: send_push_to_manager(subs_registry, j[0], j[1], j[2], tag=j[3], dead_eps_out=dead_eps), bh_jobs))
                            if dead_eps:
                                prune_dead_endpoints(dead_eps)
                    except Exception as e:
                        print("Bet Hector lock push error:", e)
            except Exception:
                pass

        state_key = f"cdp_push_state_gw_{current_gw}"
        gw_state = dl_state if deadline_gw == current_gw else upstash_get_json(state_key, {
            "waiver_1h_sent": False,
            "waiver_passed_sent": False,
            "lineup_1h_sent": False,
            "lineup_passed_sent": False,
            "players": {}
        })

        # 2. Check Live EPL Player Events Across All 4 Leagues (only refresh active GW)
        for k in list(_MEMORY_CACHE.keys()):
            if k[0] in ("cached_all_fixtures", "compute_cbwcbw_tracker"):
                _MEMORY_CACHE.pop(k, None)
            elif k[0] in ("cached_live_event", "cached_epl_fixtures") and len(k[1]) > 0 and k[1][0] == current_gw:
                _MEMORY_CACHE.pop(k, None)
            elif k[0] == "evaluate_cup_manager_gw" and len(k[1]) > 1 and k[1][1] == current_gw:
                _MEMORY_CACHE.pop(k, None)

        gw_fixtures = cached_epl_fixtures(current_gw) or [f for f in all_fixtures if f.get("event") == current_gw]
        if not static_data or not any(f.get("started", False) for f in gw_fixtures):
            if not gw_state.get("players"):
                gw_state["players"] = {"_seeded": True}
                upstash_set_json(state_key, gw_state)
            return

        live_data = cached_live_event(current_gw)
        live_elements = live_data.get("elements", {}) if live_data else {}
        if not live_elements:
            return

        pos_map = {item["id"]: item["singular_name_short"] for item in static_data["element_types"]}
        team_map = {item["id"]: item["short_name"] for item in static_data["teams"]}
        element_lookup = {item["id"]: item for item in static_data["elements"]}

        finished_clubs = set()
        started_clubs = set()
        club_minutes = {}
        club_max_mins = {}
        for f in gw_fixtures:
            if f.get("started", False):
                started_clubs.add(f.get("team_h"))
                started_clubs.add(f.get("team_a"))
            if f.get("finished", False) or f.get("finished_provisional", False):
                finished_clubs.add(f.get("team_h"))
                finished_clubs.add(f.get("team_a"))

        for elem_str_id, e_info in live_elements.items():
            try:
                c_id = element_lookup.get(int(elem_str_id), {}).get("team")
                if c_id:
                    m_val = safe_int((e_info.get("stats", {}) if isinstance(e_info, dict) else {}).get("minutes", 0))
                    club_minutes[c_id] = club_minutes.get(c_id, 0) + m_val
                    if m_val > club_max_mins.get(c_id, 0):
                        club_max_mins[c_id] = m_val
            except Exception:
                pass

        prev_players = gw_state.get("players", {})
        has_real_prev = any(k != "_seeded" for k in prev_players.keys())
        already_mid_match = any(safe_int(f.get("minutes", 0)) > 10 or f.get("finished", False) for f in gw_fixtures)
        is_first_baseline = False
        curr_players = dict(prev_players) if isinstance(prev_players, dict) else {}
        curr_players.pop("_seeded", None)
        player_new_events = {}
        player_cs_gone_events = {}

        for elem_str_id, e_info in live_elements.items():
            try:
                eid = int(elem_str_id)
            except Exception:
                continue
            raw_elem = element_lookup.get(eid, {})
            if not raw_elem:
                continue
            pos_type = raw_elem.get("element_type", 1)
            pos_str = pos_map.get(pos_type, "MID")
            club_id = raw_elem.get("team")
            if club_id not in started_clubs:
                continue
            club_short = str(team_map.get(club_id, "PL")).upper()
            p_name = str(raw_elem.get("web_name", "Unknown"))

            stats = e_info.get("stats", {}) if isinstance(e_info, dict) else {}

            g = safe_int(stats.get("goals_scored", 0))
            a = safe_int(stats.get("assists", 0))
            og = safe_int(stats.get("own_goals", 0))
            saves_tiers = safe_int(stats.get("saves", 0)) // 3 if pos_str == "GKP" else 0
            raw_saves = safe_int(stats.get("saves", 0))
            p_saved = safe_int(stats.get("penalties_saved", 0))
            p_missed = safe_int(stats.get("penalties_missed", 0))
            p_mins = safe_int(stats.get("minutes", 0))
            rc = safe_int(stats.get("red_cards", 0))
            cs_val = safe_int(stats.get("clean_sheets", 0))
            gc = safe_int(stats.get("goals_conceded", 0))
            c_max = club_max_mins.get(club_id, 0)

            old = prev_players.get(str(eid), {}) if isinstance(prev_players.get(str(eid)), dict) else {}
            old_mins = safe_int(old.get("mins", 0))
            old_c_max = safe_int(old.get("c_max", 0))
            was_starter = bool(old.get("was_starter", False)) or (p_mins > 0 and (c_max - p_mins) <= 1)

            # Clean Sheets: GKP & DEF lock in +4 pts either at Full Time OR when subbed off after 60+ mins with clean_sheets > 0 and 0 red cards
            is_club_ft = (club_id in finished_clubs)
            is_subbed_off_cs = (
                not is_club_ft
                and pos_str in ["GKP", "DEF"]
                and cs_val > 0
                and rc == 0
                and p_mins >= 60
                and (c_max - p_mins) >= 2
                and (was_starter or (old_c_max > 0 and c_max > old_c_max and p_mins == old_mins))
            )
            cs_ft = 1 if (pos_str in ["GKP", "DEF"] and cs_val > 0 and (is_club_ft or is_subbed_off_cs or safe_int(old.get("cs_ft", 0)) > 0)) else 0

            # Clean Sheet Gone (GKP & DEF Only): fires strictly on first goal conceded (0 to 1+) for CS eligible GKP/DEF
            can_lose_cs = (
                pos_str in ["GKP", "DEF"]
                and p_mins > 0
                and (was_starter or (c_max - p_mins) <= 35)
                and (rc == 0 or p_mins >= 60)
                and cs_ft == 0
            )
            if old and ("cs_gone" not in old or safe_int(old.get("gc", 0)) > 0):
                old_cs_gone = 1 if (pos_str in ["GKP", "DEF"] and safe_int(old.get("gc", gc)) > 0) else 0
            else:
                old_cs_gone = safe_int(old.get("cs_gone", 0))
            cs_gone_seq = safe_int(old.get("cs_gone_seq", 0))
            cs_gone = 1 if (can_lose_cs and gc > 0) else 0
            fire_cs_gone = (not is_first_baseline and cs_gone > old_cs_gone)
            if fire_cs_gone:
                cs_gone_seq += 1

            snap = {
                "g": g, "a": a, "og": og, "save_pts": saves_tiers,
                "ps": p_saved, "pm": p_missed, "cs_ft": cs_ft,
                "gc": gc, "cs_gone": cs_gone, "cs_gone_seq": cs_gone_seq,
                "mins": p_mins, "c_max": c_max, "was_starter": was_starter
            }
            curr_players[str(eid)] = snap

            if not is_first_baseline:
                evs = []
                if g > old.get("g", 0):
                    evs.append(("⚽ GOAL!", f"{p_name} ({club_short}) scored a goal!", f"g{g}"))
                if a > old.get("a", 0):
                    evs.append(("🎯 ASSIST!", f"{p_name} ({club_short}) registered an assist!", f"a{a}"))
                if og > old.get("og", 0):
                    evs.append(("🛑 OWN GOAL!", f"{p_name} ({club_short}) scored an own goal (-2 pts)!", f"og{og}"))
                if saves_tiers > old.get("save_pts", 0):
                    evs.append(("🧤 SAVE POINT!", f"{p_name} ({club_short}) reached {raw_saves} saves (+{saves_tiers} pt)!", f"sv{saves_tiers}"))
                if p_saved > old.get("ps", 0):
                    evs.append(("🧤 PENALTY SAVED!", f"{p_name} ({club_short}) saved a penalty (+5 pts)!", f"ps{p_saved}"))
                if p_missed > old.get("pm", 0):
                    evs.append(("❌ PENALTY MISSED!", f"{p_name} ({club_short}) missed a penalty (-2 pts)!", f"pm{p_missed}"))
                if cs_ft > old.get("cs_ft", 0):
                    if is_subbed_off_cs and not is_club_ft:
                        evs.append(("🛡️ SUBBED OFF • CLEAN SHEET!", f"{p_name} ({club_short}) was subbed off on {p_mins}' with a Clean Sheet locked in (+4 pts)!", f"cs{cs_ft}"))
                    else:
                        evs.append(("🛡️ FT CLEAN SHEET!", f"{p_name} ({club_short}) locked in a Full Time Clean Sheet (+4 pts)!", f"cs{cs_ft}"))

                if evs:
                    player_new_events[eid] = evs

                if fire_cs_gone:
                    csg_desc = (
                        f"{p_name} ({club_short}) conceded a goal (4 pts wiped)!"
                        if p_mins >= 60
                        else f"{p_name} ({club_short}) conceded a goal!"
                    )
                    player_cs_gone_events[eid] = [(csg_desc, f"csg{cs_gone_seq}")]

        gw_state["players"] = curr_players
        # Save state to Upstash BEFORE dispatching pushes so overlapping pings/deploys never double-send
        upstash_set_json(state_key, gw_state)

        if player_new_events or player_cs_gone_events:
            # 1. Fetch all 4 division details in parallel
            with ThreadPoolExecutor(max_workers=4) as l_ex:
                div_list = list(l_ex.map(lambda lid: (lid, cached_league_data(lid)[0]), [63, 320, 378, 240]))

            # 2. Pre-warm all 32 managers' GW picks in parallel so cache expiry never causes sequential delays
            all_entry_ids = []
            for _, ld in div_list:
                if ld:
                    for e in ld.get("league_entries", []):
                        if e.get("entry_id"):
                            all_entry_ids.append(e["entry_id"])
            if all_entry_ids:
                with ThreadPoolExecutor(max_workers=10) as p_ex:
                    list(p_ex.map(lambda eid: cached_entry_event(eid, current_gw), all_entry_ids))

            push_jobs = []
            mgr_live_eval = {}
            for _, ld in div_list:
                if not ld:
                    continue
                entries = ld.get("league_entries", [])
                lentry_map = {e["id"]: e for e in entries}
                gw_matches = [m for m in ld.get("matches", []) if m.get("event") == current_gw]

                for m in gw_matches:
                    e1 = lentry_map.get(m["league_entry_1"], {})
                    e2 = lentry_map.get(m["league_entry_2"], {})
                    a1 = engine.get_manager_alias(e1.get("player_first_name", ""), e1.get("player_last_name", ""))
                    a2 = engine.get_manager_alias(e2.get("player_first_name", ""), e2.get("player_last_name", ""))

                    p1 = cached_entry_event(e1.get("entry_id"), current_gw)
                    p2 = cached_entry_event(e2.get("entry_id"), current_gw)
                    s1_recs, b1_recs, s1_live, _, _, _, _, _ = full_evaluate_lineup(p1, live_elements, element_lookup, club_minutes, pos_map, team_map, current_gw, gw_fixtures)
                    s2_recs, b2_recs, s2_live, _, _, _, _, _ = full_evaluate_lineup(p2, live_elements, element_lookup, club_minutes, pos_map, team_map, current_gw, gw_fixtures)

                    act1, inact1 = split_squad_records(s1_recs, b1_recs)
                    act2, inact2 = split_squad_records(s2_recs, b2_recs)

                    act1_ids = {p["id"] for p in act1}
                    bench1_ids = {p["id"] for p in inact1}
                    act2_ids = {p["id"] for p in act2}
                    bench2_ids = {p["id"] for p in inact2}

                    mgr_live_eval[a1.strip().lower()] = {"alias": a1, "score": s1_live, "act_ids": act1_ids, "bench_ids": bench1_ids}
                    mgr_live_eval[a2.strip().lower()] = {"alias": a2, "score": s2_live, "act_ids": act2_ids, "bench_ids": bench2_ids}

                    scoreline = f"League Live: {a1} {s1_live} - {s2_live} {a2}"

                    def queue_pair_alerts(mgr_me, mgr_opp, my_act_ids, my_bench_ids, opp_act_ids, opp_bench_ids):
                        for eid, ev_list in player_new_events.items():
                            for ev_tag, ev_desc, ev_code in ev_list:
                                unique_tag = f"ev-{current_gw}-{mgr_me}-{eid}-{ev_code}"
                                if eid in my_act_ids:
                                    title = f"🟢 FOR YOU • {ev_tag}"
                                    body = f"{ev_desc} (In your active XI) | {scoreline}"
                                    push_jobs.append((mgr_me, title, body, unique_tag))
                                elif eid in my_bench_ids:
                                    title = f"🪑 YOUR BENCH • {ev_tag}"
                                    body = f"{ev_desc} (On your bench) | {scoreline}"
                                    push_jobs.append((mgr_me, title, body, unique_tag))
                                elif eid in opp_act_ids:
                                    title = f"🔴 AGAINST YOU • League ({mgr_opp}) • {ev_tag}"
                                    body = f"{ev_desc} (In {mgr_opp}'s active XI) | {scoreline}"
                                    push_jobs.append((mgr_me, title, body, unique_tag))
                                elif eid in opp_bench_ids:
                                    title = f"🪑 OPP BENCH • League ({mgr_opp}) • {ev_tag}"
                                    body = f"{ev_desc} (On {mgr_opp}'s bench) | {scoreline}"
                                    push_jobs.append((mgr_me, title, body, unique_tag))

                    def queue_cs_gone_pair_alerts(mgr_me, mgr_opp, my_act_ids, my_bench_ids, opp_act_ids, opp_bench_ids):
                        for eid, csg_list in player_cs_gone_events.items():
                            for csg_desc, ev_code in csg_list:
                                unique_tag = f"ev-{current_gw}-{mgr_me}-{eid}-{ev_code}"
                                if eid in my_act_ids:
                                    title = "🔴 AGAINST YOU • 💔 CLEAN SHEET GONE!"
                                    body = f"{csg_desc} (In your active XI) | {scoreline}"
                                    push_jobs.append((mgr_me, title, body, unique_tag))
                                elif eid in my_bench_ids:
                                    title = "🪑 YOUR BENCH • 💔 CLEAN SHEET GONE!"
                                    body = f"{csg_desc} (On your bench) | {scoreline}"
                                    push_jobs.append((mgr_me, title, body, unique_tag))
                                elif eid in opp_act_ids:
                                    title = f"🟢 FOR YOU • League ({mgr_opp}) • 💥 CLEAN SHEET GONE!"
                                    body = f"{csg_desc} (In {mgr_opp}'s active XI) | {scoreline}"
                                    push_jobs.append((mgr_me, title, body, unique_tag))
                                elif eid in opp_bench_ids:
                                    title = f"🪑 OPP BENCH • League ({mgr_opp}) • 💥 CLEAN SHEET GONE!"
                                    body = f"{csg_desc} (On {mgr_opp}'s bench) | {scoreline}"
                                    push_jobs.append((mgr_me, title, body, unique_tag))

                    queue_pair_alerts(a1, a2, act1_ids, bench1_ids, act2_ids, bench2_ids)
                    queue_pair_alerts(a2, a1, act2_ids, bench2_ids, act1_ids, bench1_ids)
                    queue_cs_gone_pair_alerts(a1, a2, act1_ids, bench1_ids, act2_ids, bench2_ids)
                    queue_cs_gone_pair_alerts(a2, a1, act2_ids, bench2_ids, act1_ids, bench1_ids)

            # 3. Check Cup & Bucket Opponent Alerts (Isolated so League alerts can never be disrupted)
            try:
                cup_df = load_cup_matches_df()
                if cup_df is not None and not cup_df.empty and mgr_live_eval:
                    gw_cup_ties = cup_df[cup_df["Week"] == current_gw]
                    for _, c_row in gw_cup_ties.iterrows():
                        cm1 = str(c_row.get("Team 1", "")).strip()
                        cm2 = str(c_row.get("Team 2", "")).strip()
                        if not cm1 or not cm2 or cm1.lower() == "nan" or cm2.lower() == "nan":
                            continue
                        info1 = mgr_live_eval.get(cm1.lower())
                        info2 = mgr_live_eval.get(cm2.lower())
                        if not info1 or not info2:
                            continue

                        ca1, cs1 = info1["alias"], info1["score"]
                        ca2, cs2 = info2["alias"], info2["score"]
                        cup_scoreline = f"Cup Live: {ca1} {cs1} - {cs2} {ca2}"

                        def queue_cup_against_alerts(mgr_me, mgr_opp, opp_act_ids, opp_bench_ids):
                            for eid, ev_list in player_new_events.items():
                                for ev_tag, ev_desc, ev_code in ev_list:
                                    unique_cup_tag = f"ev-cup-{current_gw}-{mgr_me}-{eid}-{ev_code}"
                                    if eid in opp_act_ids:
                                        title = f"🔴 AGAINST YOU • Cup ({mgr_opp}) • {ev_tag}"
                                        body = f"{ev_desc} (In {mgr_opp}'s active XI) | {cup_scoreline}"
                                        push_jobs.append((mgr_me, title, body, unique_cup_tag))
                                    elif eid in opp_bench_ids:
                                        title = f"🪑 OPP BENCH • Cup ({mgr_opp}) • {ev_tag}"
                                        body = f"{ev_desc} (On {mgr_opp}'s bench) | {cup_scoreline}"
                                        push_jobs.append((mgr_me, title, body, unique_cup_tag))

                        def queue_cup_cs_gone_alerts(mgr_me, mgr_opp, opp_act_ids, opp_bench_ids):
                            for eid, csg_list in player_cs_gone_events.items():
                                for csg_desc, ev_code in csg_list:
                                    unique_cup_tag = f"ev-cup-{current_gw}-{mgr_me}-{eid}-{ev_code}"
                                    if eid in opp_act_ids:
                                        title = f"🟢 FOR YOU • Cup ({mgr_opp}) • 💥 CLEAN SHEET GONE!"
                                        body = f"{csg_desc} (In {mgr_opp}'s active XI) | {cup_scoreline}"
                                        push_jobs.append((mgr_me, title, body, unique_cup_tag))
                                    elif eid in opp_bench_ids:
                                        title = f"🪑 OPP BENCH • Cup ({mgr_opp}) • 💥 CLEAN SHEET GONE!"
                                        body = f"{csg_desc} (On {mgr_opp}'s bench) | {cup_scoreline}"
                                        push_jobs.append((mgr_me, title, body, unique_cup_tag))

                        queue_cup_against_alerts(ca1, ca2, info2["act_ids"], info2["bench_ids"])
                        queue_cup_against_alerts(ca2, ca1, info1["act_ids"], info1["bench_ids"])
                        queue_cup_cs_gone_alerts(ca1, ca2, info2["act_ids"], info2["bench_ids"])
                        queue_cup_cs_gone_alerts(ca2, ca1, info1["act_ids"], info1["bench_ids"])
            except Exception as cup_push_err:
                print("Cup push scanner warning:", cup_push_err)

            if push_jobs:
                jobs_by_mgr = {}
                for job in push_jobs:
                    jobs_by_mgr.setdefault(job[0], []).append(job)

                dead_eps = set()
                def _send_mgr_queue(m_jobs):
                    for idx, j in enumerate(m_jobs):
                        if idx > 0:
                            time.sleep(0.35)
                        send_push_to_manager(subs_registry, j[0], j[1], j[2], tag=j[3], dead_eps_out=dead_eps)

                with ThreadPoolExecutor(max_workers=10) as push_ex:
                    list(push_ex.map(_send_mgr_queue, jobs_by_mgr.values()))

                if dead_eps:
                    prune_dead_endpoints(dead_eps)
    except Exception as e:
        print("Push scanner error:", e)
    finally:
        try:
            _PUSH_SCAN_LOCK.release()
        except Exception:
            pass

@app.on_event("startup")
def start_background_push_daemon():
    global _AUTO_LOOP_STARTED
    if _AUTO_LOOP_STARTED:
        return
    _AUTO_LOOP_STARTED = True
    import threading
    def _daemon_loop():
        time.sleep(5)
        while True:
            try:
                run_automated_push_checks()
            except Exception:
                pass
            time.sleep(30)
    t = threading.Thread(target=_daemon_loop, daemon=True)
    t.start()