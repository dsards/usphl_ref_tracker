from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime
import io
import json
import os
import re
import threading
import time
from collections import defaultdict
from typing import Callable, Dict, List, Optional, Tuple
from urllib.parse import urljoin
import requests
from requests.adapters import HTTPAdapter
from bs4 import BeautifulSoup
from pypdf import PdfReader
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

DEFAULT_GAMESHEET_TEMPLATES = [
    "https://stats.usphl.timetoscore.com/generate-scorecard.php?game_id={game_id}",
    "https://stats.usphl.timetoscore.com/oss-scoresheet?game_id={game_id}&mode=display",
]

OUTPUT_XLSX = "usphl_officials_stats_2026_27.xlsx"
CACHE_JSON = "usphl_games_cache.json"
SEASON_START_DATE = date(2026, 8, 15)  # Separates 2026-27 games from 2025-26
SEASON_END_DATE = date(2027, 6, 30)    # Covers Dineen Cup & Nationals
DEFAULT_MAX_WORKERS = 12
CACHE_FLUSH_EVERY = 50
MAX_CONSECUTIVE_UNPLAYED = 20
MAX_CONSECUTIVE_ERRORS = 12
PROBE_DELAY = 0.10

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    )
}


def clean_text(value: str) -> str:
    return " ".join(str(value).split()).strip()


def split_offense_and_rule(offense_raw: str) -> Tuple[str, str]:
    cleaned = clean_text(offense_raw)
    match = re.search(r"\s*\(([^()]+)\)\s*$", cleaned)
    if match and re.search(r"\d", match.group(1)):
        rule_code = match.group(1).strip()
        infraction = cleaned[: match.start()].strip()
        return infraction, rule_code
    return cleaned, ""


def fmt_num(value: float):
    return int(value) if float(value).is_integer() else round(value, 2)


def display_length(value, num_format: Optional[str]) -> int:
    if value is None:
        return 0
    if isinstance(value, float):
        if num_format == "0.0%":
            return len(f"{value * 100:.1f}%")
        if num_format == "+0.00;-0.00;0.00":
            return len(f"{value:+.2f}")
        if num_format == "0.00":
            return len(f"{value:.2f}")
        return len(f"{value:g}")
    if isinstance(value, int):
        if num_format == "+#,##0;-#,##0;0":
            return len(f"{value:+,}")
        if num_format == "#,##0":
            return len(f"{value:,}")
        return len(str(value))
    return len(str(value))


def parse_date_to_obj(date_str: str) -> Optional[date]:
    """Convert common TimeToScore date formats into a datetime.date object."""
    if not date_str:
        return None
    normalized = clean_text(date_str)
    normalized = re.sub(
        r"^(?:Mon|Tue|Tues|Wed|Thu|Thur|Thurs|Fri|Sat|Sun)[a-z]*\.?,?\s+",
        "",
        normalized,
        flags=re.I,
    )
    normalized = re.sub(r"\bSept\.?\b", "Sep", normalized, flags=re.I)
    normalized = re.sub(r"\b([A-Za-z]{3})\.", r"\1", normalized)

    formats = (
        "%b %d, %Y",
        "%B %d, %Y",
        "%b %d %Y",
        "%B %d %Y",
        "%Y-%m-%d",
        "%m/%d/%Y",
        "%m/%d/%y",
        "%m-%d-%Y",
        "%m-%d-%y",
        "%d-%b-%Y",
        "%d %b %Y",
        "%d %B %Y",
    )
    for fmt in formats:
        try:
            return datetime.strptime(normalized, fmt).date()
        except ValueError:
            continue
    return None


def _build_session() -> requests.Session:
    """Create a configured requests.Session with connection keep-alive pooling."""
    session = requests.Session()
    adapter = HTTPAdapter(pool_connections=4, pool_maxsize=4)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    session.headers.update(HEADERS)
    return session


def fetch_url(session: requests.Session, url: str, retries: int = 2) -> requests.Response:
    last_exc = None
    for attempt in range(retries):
        try:
            resp = session.get(url, headers=HEADERS, timeout=20)
            resp.raise_for_status()
            return resp
        except requests.RequestException as exc:
            last_exc = exc
            if attempt < retries - 1:
                time.sleep(0.5)
    if last_exc is not None:
        raise last_exc
    raise RuntimeError(f"Failed to fetch {url}")


# --- JSON Cache Helpers ---

def _serialize_game_for_cache(game: dict) -> dict:
    """Convert a parsed game dict into JSON-safe fields."""
    date_obj = game.get("date_obj")
    date_iso = date_obj.isoformat() if isinstance(date_obj, date) else (game.get("date_iso") or "")
    return {
        "game_id": int(game["game_id"]),
        "league": game.get("league", "USPHL"),
        "date": game.get("date", ""),
        "date_iso": date_iso,
        "away_team": game.get("away_team", "Visitor"),
        "home_team": game.get("home_team", "Home"),
        "referees": list(game.get("referees", [])),
        "linesmen": list(game.get("linesmen", [])),
        "penalties": list(game.get("penalties", [])),
    }


def _deserialize_game_from_cache(raw: dict) -> Optional[dict]:
    if not isinstance(raw, dict) or "game_id" not in raw:
        return None
    date_obj = None
    date_iso = raw.get("date_iso") or ""
    if date_iso:
        try:
            date_obj = date.fromisoformat(date_iso)
        except ValueError:
            date_obj = parse_date_to_obj(raw.get("date", ""))
    elif raw.get("date"):
        date_obj = parse_date_to_obj(raw.get("date", ""))

    return {
        "game_id": int(raw["game_id"]),
        "league": raw.get("league", "USPHL"),
        "date": raw.get("date", ""),
        "date_iso": date_iso,
        "date_obj": date_obj,
        "away_team": raw.get("away_team", "Visitor"),
        "home_team": raw.get("home_team", "Home"),
        "referees": list(raw.get("referees", [])),
        "linesmen": list(raw.get("linesmen", [])),
        "penalties": list(raw.get("penalties", [])),
    }


def load_game_cache(cache_path: str = CACHE_JSON) -> Dict[int, dict]:
    """Load cached completed games keyed by integer game_id."""
    if not cache_path or not os.path.exists(cache_path):
        return {}
    try:
        with open(cache_path, "r", encoding="utf-8") as f:
            payload = json.load(f)
    except (OSError, ValueError):
        return {}

    raw_games = payload.get("games", payload) if isinstance(payload, dict) else {}
    if not isinstance(raw_games, dict):
        return {}

    cache: Dict[int, dict] = {}
    for key, val in raw_games.items():
        game = _deserialize_game_from_cache(val)
        if game is not None:
            cache[int(key)] = game
    return cache


def save_game_cache(cache: Dict[int, dict], cache_path: str = CACHE_JSON) -> None:
    """Atomically write cached completed games to JSON so partial failures never corrupt the file."""
    if not cache_path:
        return
    serialized = {
        "version": 1,
        "updated_at": datetime.utcnow().isoformat(timespec="seconds") + "Z",
        "game_count": len(cache),
        "games": {str(gid): _serialize_game_for_cache(g) for gid, g in sorted(cache.items())},
    }
    tmp_path = f"{cache_path}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(serialized, f, separators=(",", ":"))
    os.replace(tmp_path, cache_path)


def get_cache_stats(cache_path: str = CACHE_JSON) -> dict:
    """Return summary counts for displaying cache status in Streamlit."""
    cache = load_game_cache(cache_path)
    if not cache:
        return {"count": 0, "min_id": None, "max_id": None, "updated_ts": None}
    updated_ts = datetime.fromtimestamp(os.path.getmtime(cache_path)).strftime("%b %d, %Y %I:%M %p")
    return {
        "count": len(cache),
        "min_id": min(cache.keys()),
        "max_id": max(cache.keys()),
        "updated_ts": updated_ts,
    }


def clear_game_cache(cache_path: str = CACHE_JSON) -> bool:
    if cache_path and os.path.exists(cache_path):
        os.remove(cache_path)
        return True
    return False


def import_game_cache_bytes(raw_bytes: bytes, cache_path: str = CACHE_JSON) -> int:
    """Merge an uploaded JSON cache file into the local cache and return total cached games."""
    payload = json.loads(raw_bytes.decode("utf-8"))
    raw_games = payload.get("games", payload) if isinstance(payload, dict) else {}
    if not isinstance(raw_games, dict):
        raise ValueError("Invalid cache JSON format.")

    existing = load_game_cache(cache_path)
    for key, val in raw_games.items():
        game = _deserialize_game_from_cache(val)
        if game is not None:
            existing[int(key)] = game

    save_game_cache(existing, cache_path)
    return len(existing)


# --- PDF & Text Parsing ---

def split_names(raw: str) -> List[str]:
    text = clean_text(raw)
    if not text or text.lower() in ("n/a", "none", "tbd", "-", "--"):
        return []
    parts = re.split(r"\s*(?:,|/|;|&|\band\b)\s*", text)
    results = []
    for part in parts:
        name = re.sub(r"^(?:#?\d+[:.)-]?\s*)", "", part).strip()
        if (
            name
            and len(name) > 1
            and not re.match(r"^(?:referee|ref|linesman|linesmen|linesperson|official)s?$", name, flags=re.I)
        ):
            if name not in results:
                results.append(name)
    return results


def detect_league_from_text(text: str, fallback: str = "USPHL") -> str:
    upper = text.upper()
    if "NCDC" in upper:
        return "NCDC"
    if "PREMIER" in upper:
        return "USPHL Premier"
    return fallback


def extract_pdf_text(pdf_bytes: bytes) -> str:
    """Extract readable text from a PDF gamesheet using an isolated PdfReader per call."""
    reader = PdfReader(io.BytesIO(pdf_bytes), strict=False)
    pages = []
    for page in reader.pages:
        try:
            txt = page.extract_text(extraction_mode="layout") or ""
        except Exception:
            txt = page.extract_text() or ""
        if txt.strip():
            pages.append(txt)
    return "\n".join(pages)


def parse_officials_from_pdf_text(text: str) -> Tuple[List[str], List[str]]:
    referees: List[str] = []
    linesmen: List[str] = []

    def add_unique(target: List[str], names: List[str]):
        for n in names:
            if n not in target:
                target.append(n)

    ref_label_re = re.compile(r"^(?:referee|ref)(?:s|\s*#?\d)?$", flags=re.I)
    line_label_re = re.compile(r"^(?:linesman|linesmen|linesperson|linespersons|line)(?:\s*#?\d)?$", flags=re.I)

    for raw_line in text.splitlines():
        if not raw_line.strip():
            continue

        segments = [s.strip() for s in re.split(r"\s{3,}", raw_line) if s.strip()]
        for idx, seg in enumerate(segments):
            if ":" in seg:
                label, val = seg.split(":", 1)
                lbl = label.strip()
                val = val.strip()
                if not val and idx + 1 < len(segments) and ":" not in segments[idx + 1]:
                    val = segments[idx + 1]
                if ref_label_re.match(lbl):
                    add_unique(referees, split_names(val))
                elif line_label_re.match(lbl):
                    add_unique(linesmen, split_names(val))
            else:
                lbl = seg.rstrip(":").strip()
                next_seg = segments[idx + 1] if idx + 1 < len(segments) else ""
                if next_seg and ":" not in next_seg:
                    if ref_label_re.match(lbl):
                        add_unique(referees, split_names(next_seg))
                    elif line_label_re.match(lbl):
                        add_unique(linesmen, split_names(next_seg))

    return referees, linesmen


def parse_teams_and_date_from_pdf(text: str) -> Tuple[str, str, str]:
    away_team = ""
    home_team = ""
    game_date = ""

    for raw_line in text.splitlines()[:45]:
        line = raw_line.strip()
        if not line:
            continue

        segments = [s.strip() for s in re.split(r"\s{3,}", line) if s.strip()]
        for idx, seg in enumerate(segments):
            if ":" in seg:
                lbl, val = seg.split(":", 1)
                lbl_low = lbl.strip().lower()
                val = val.strip()
                if not val and idx + 1 < len(segments) and ":" not in segments[idx + 1]:
                    val = segments[idx + 1]
                if not away_team and lbl_low in ("visitor", "visiting", "visiting team", "away", "away team"):
                    away_team = val
                elif not home_team and lbl_low in ("home", "home team"):
                    home_team = val
                elif not game_date and lbl_low in ("date", "game date"):
                    game_date = val

        if not (away_team and home_team):
            vs_match = re.search(
                r"^([A-Za-z0-9 .'\-&]+?)\s+(?:at|@|vs\.?)\s+([A-Za-z0-9 .'\-&]+?)(?:\s{2,}|$)",
                line,
            )
            if vs_match:
                away_team = away_team or vs_match.group(1).strip()
                home_team = home_team or vs_match.group(2).strip()

    if not game_date:
        date_match = re.search(
            r"((?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},?\s+\d{4}|\d{4}-\d{2}-\d{2}|\d{1,2}/\d{1,2}/\d{2,4})",
            text[:1500],
            flags=re.I,
        )
        if date_match:
            game_date = date_match.group(1)

    return away_team, home_team, game_date


def parse_penalties_from_pdf_text(text: str, away_team: str, home_team: str) -> List[dict]:
    penalties: List[dict] = []
    in_penalties = False
    current_side = ""

    row_patterns = [
        re.compile(
            r"^(?P<period>[1-3]|OT\d?|SO|1st|2nd|3rd)\s+(?P<side>V|H|VIS|AWAY|HOME)\s+"
            r"(?P<player>#?\d+(?:\s+[A-Za-z.'\-]+)?)\s+(?P<mins>\d+(?:\.\d{1,2}|:00)?)\s+"
            r"(?P<offense>.+?)\s+(?P<time>\d{1,2}:\d{2})\b",
            flags=re.I,
        ),
        re.compile(
            r"^(?P<period>[1-3]|OT\d?|SO|1st|2nd|3rd)\s+(?P<time>\d{1,2}:\d{2})\s+"
            r"(?P<player>#?\d+(?:\s+[A-Za-z.'\-]+)?)\s+(?P<offense>[A-Za-z][A-Za-z0-9 /\-().']+?)\s+"
            r"(?P<mins>\d+(?:\.\d{1,2}|:00)?)\b",
            flags=re.I,
        ),
        re.compile(
            r"^(?P<period>[1-3]|OT\d?|SO|1st|2nd|3rd)\s+(?P<player>#?\d+(?:\s+[A-Za-z.'\-]+)?)\s+"
            r"(?P<offense>[A-Za-z][A-Za-z0-9 /\-().']+?)\s+(?P<mins>\d+(?:\.\d{1,2}|:00)?)\s+"
            r"(?P<time>\d{1,2}:\d{2})\b",
            flags=re.I,
        ),
    ]

    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        upper = line.upper()

        if "PENALT" in upper:
            in_penalties = True
            if "VISITOR" in upper or "AWAY" in upper:
                current_side = "V"
            elif "HOME" in upper:
                current_side = "H"
            continue

        if in_penalties and any(stop in upper for stop in ("GOALIE", "GOALTEND", "SCORING SUMMARY", "OFFICIALS", "SIGNATURES")):
            if "PENALT" not in upper:
                in_penalties = False
                continue

        if not in_penalties:
            continue

        if upper.startswith(("VISITOR", "AWAY")):
            current_side = "V"
        elif upper.startswith("HOME"):
            current_side = "H"

        chunks = [c.strip() for c in re.split(r"\s{6,}", raw_line) if c.strip()]
        if len(chunks) == 2:
            chunk_sides = [("V", chunks[0]), ("H", chunks[1])]
        else:
            chunk_sides = [(current_side, line)]

        for default_side, chunk in chunk_sides:
            for pat in row_patterns:
                m = pat.match(chunk)
                if not m:
                    continue
                gd = m.groupdict()
                side_raw = (gd.get("side") or default_side or "").upper()
                side = "H" if side_raw.startswith("H") else ("V" if side_raw.startswith(("V", "A")) else "")
                mins_str = gd["mins"].replace(":00", "")
                try:
                    minutes = float(mins_str)
                except ValueError:
                    minutes = 0.0

                infraction, rule_code = split_offense_and_rule(gd["offense"])
                team = home_team if side == "H" else (away_team if side == "V" else "")
                penalties.append(
                    {
                        "period": gd["period"],
                        "side": side,
                        "team": team,
                        "player": clean_text(gd["player"]),
                        "minutes": minutes,
                        "infraction": infraction,
                        "rule_code": rule_code,
                        "time": gd["time"],
                    }
                )
                break

    return penalties


def extract_text_from_response(resp: requests.Response) -> Tuple[str, bool]:
    content_type = resp.headers.get("Content-Type", "").lower()
    is_pdf = "application/pdf" in content_type or resp.content[:5] == b"%PDF-"
    if is_pdf:
        return extract_pdf_text(resp.content), True
    soup = BeautifulSoup(resp.text, "html.parser")
    return soup.get_text("\n"), False


def parse_gamesheet_response(resp: requests.Response, fallback_league: str = "USPHL") -> Tuple[Optional[dict], str]:
    """Parse completed gamesheet (PDF or HTML) into structured data."""
    text, _ = extract_text_from_response(resp)
    if len(text.strip()) < 50:
        return None, text

    if re.search(r"invalid game|game not found|not been played", text, flags=re.I):
        return None, text

    away_team, home_team, game_date = parse_teams_and_date_from_pdf(text)
    date_obj = parse_date_to_obj(game_date)
    referees, linesmen = parse_officials_from_pdf_text(text)
    penalties = parse_penalties_from_pdf_text(text, away_team, home_team)
    detected_league = detect_league_from_text(text, fallback=fallback_league)

    if not referees and not linesmen and not penalties:
        return None, text

    return (
        {
            "league": detected_league,
            "date": game_date,
            "date_iso": date_obj.isoformat() if date_obj else "",
            "date_obj": date_obj,
            "away_team": away_team or "Visitor",
            "home_team": home_team or "Home",
            "referees": referees,
            "linesmen": linesmen,
            "penalties": penalties,
        },
        text,
    )


# --- Season Boundary Finder ---

def probe_game_metadata(
    session: requests.Session,
    game_id: int,
    templates: List[str],
    cache: Dict[int, Optional[dict]],
) -> Optional[dict]:
    if game_id in cache:
        return cache[game_id]
    if game_id < 1:
        cache[game_id] = None
        return None

    for tpl in templates:
        url = tpl.format(game_id=game_id)
        try:
            resp = fetch_url(session, url, retries=1)
            text, _ = extract_text_from_response(resp)
        except Exception:
            continue

        if len(text.strip()) < 40 or re.search(r"invalid game|game not found", text, flags=re.I):
            continue

        away_team, home_team, game_date = parse_teams_and_date_from_pdf(text)
        date_obj = parse_date_to_obj(game_date)
        league = detect_league_from_text(text, fallback="USPHL")

        if date_obj or away_team or home_team:
            meta = {
                "game_id": game_id,
                "date": game_date,
                "date_obj": date_obj,
                "league": league,
                "away_team": away_team,
                "home_team": home_team,
            }
            cache[game_id] = meta
            time.sleep(PROBE_DELAY)
            return meta

    cache[game_id] = None
    time.sleep(PROBE_DELAY)
    return None


def probe_cluster(
    session: requests.Session,
    center_id: int,
    templates: List[str],
    cache: Dict[int, Optional[dict]],
    offsets: Tuple[int, ...] = (0, -1, 1, -2, 2),
) -> Optional[dict]:
    for off in offsets:
        gid = center_id + off
        if gid < 1:
            continue
        meta = probe_game_metadata(session, gid, templates, cache)
        if meta and meta.get("date_obj"):
            return meta
    return None


def find_season_boundaries(
    anchor_id: int = 24313,
    season_start: date = SEASON_START_DATE,
    season_end: date = SEASON_END_DATE,
    gamesheet_templates: Optional[List[str]] = None,
    progress_cb: Optional[Callable[[str, float], None]] = None,
) -> dict:
    templates = gamesheet_templates or DEFAULT_GAMESHEET_TEMPLATES
    session = _build_session()
    cache: Dict[int, Optional[dict]] = {}

    def in_season(meta: Optional[dict]) -> bool:
        if not meta or not meta.get("date_obj"):
            return False
        return season_start <= meta["date_obj"] <= season_end

    def before_season(meta: Optional[dict]) -> bool:
        if not meta or not meta.get("date_obj"):
            return False
        return meta["date_obj"] < season_start

    try:
        if progress_cb:
            progress_cb(f"Checking anchor game_id={anchor_id}...", 0.05)

        anchor_meta = probe_cluster(session, anchor_id, templates, cache)
        if not anchor_meta:
            return {
                "success": False,
                "error": f"Could not read a valid game date near anchor game_id={anchor_id}. Test one live PDF URL first.",
                "probes_used": len(cache),
            }

        if not in_season(anchor_meta):
            return {
                "success": False,
                "error": (
                    f"Anchor game_id={anchor_meta['game_id']} is dated {anchor_meta['date']}, "
                    f"outside the {season_start} to {season_end} window. Pick a confirmed 2026-27 game ID."
                ),
                "probes_used": len(cache),
            }

        # Walk backward exponentially to bracket the start
        high_start = anchor_meta["game_id"]
        low_start = 1
        step = 16
        curr = high_start

        while curr > 1:
            candidate = max(1, curr - step)
            if progress_cb:
                progress_cb(f"Searching backward for season start (probing ~{candidate})...", 0.20)
            meta = probe_cluster(session, candidate, templates, cache)
            if in_season(meta):
                high_start = meta["game_id"]
                curr = candidate
                step = min(step * 2, 4096)
            else:
                low_start = meta["game_id"] if before_season(meta) else candidate
                break

        lo, hi = low_start, high_start
        while hi - lo > 1:
            mid = (lo + hi) // 2
            if progress_cb:
                progress_cb(f"Narrowing exact Start Game ID ({lo} to {hi})...", 0.40)
            meta = probe_game_metadata(session, mid, templates, cache)
            if meta is None:
                meta = probe_cluster(session, mid, templates, cache, offsets=(-1, 1))
            if in_season(meta):
                hi = min(hi, meta["game_id"])
                if hi <= lo:
                    break
            else:
                lo = max(lo + 1, mid)

        exact_start = hi
        for check_id in range(max(1, hi - 10), hi):
            meta = probe_game_metadata(session, check_id, templates, cache)
            if in_season(meta):
                exact_start = min(exact_start, check_id)

        # Walk forward exponentially to bracket the end
        low_end = anchor_meta["game_id"]
        high_end = low_end + 16
        step = 16
        curr = low_end

        while step <= 8192:
            candidate = curr + step
            if progress_cb:
                progress_cb(f"Searching forward for season end (probing ~{candidate})...", 0.65)
            meta = probe_cluster(session, candidate, templates, cache, offsets=(0, 1, 2, -1, -2))
            if in_season(meta):
                low_end = meta["game_id"]
                curr = candidate
                step = min(step * 2, 4096)
            else:
                high_end = candidate
                break

        lo, hi = low_end, high_end
        while hi - lo > 1:
            mid = (lo + hi) // 2
            if progress_cb:
                progress_cb(f"Narrowing exact End Game ID ({lo} to {hi})...", 0.85)
            meta = probe_game_metadata(session, mid, templates, cache)
            if meta is None:
                meta = probe_cluster(session, mid, templates, cache, offsets=(-1, 1))
            if in_season(meta):
                lo = max(lo, meta["game_id"])
                if lo >= hi:
                    break
            else:
                hi = min(hi - 1, mid)

        exact_end = lo
        for check_id in range(lo + 1, lo + 11):
            meta = probe_game_metadata(session, check_id, templates, cache)
            if in_season(meta):
                exact_end = max(exact_end, check_id)

        leagues_seen = sorted(
            {m["league"] for m in cache.values() if in_season(m) and m.get("league")}
        )

        if progress_cb:
            progress_cb("Boundary discovery complete!", 1.0)

        return {
            "success": True,
            "start_id": exact_start,
            "end_id": exact_end,
            "start_meta": cache.get(exact_start),
            "end_meta": cache.get(exact_end),
            "leagues_seen": leagues_seen,
            "probes_used": len(cache),
        }
    finally:
        session.close()


def test_single_gamesheet(url: str) -> dict:
    session = _build_session()
    try:
        resp = fetch_url(session, url)
    finally:
        session.close()

    text, is_pdf = extract_text_from_response(resp)
    parsed, _ = parse_gamesheet_response(resp)
    away, home, g_date = parse_teams_and_date_from_pdf(text)
    return {
        "status_code": resp.status_code,
        "url": resp.url,
        "is_pdf": is_pdf,
        "parsed": parsed,
        "detected_date": g_date,
        "parsed_date_obj": str(parse_date_to_obj(g_date) or ""),
        "detected_teams": f"{away} at {home}" if (away or home) else "",
        "text_preview": text[:4000],
    }


def discover_game_ids_from_schedule(session: requests.Session, schedule_url: str) -> List[int]:
    resp = fetch_url(session, schedule_url)
    ids = set()
    for match in re.finditer(r"(?:game_id|gameId)[\"'=:\s]+(\d{3,8})", resp.text):
        ids.add(int(match.group(1)))
    soup = BeautifulSoup(resp.text, "html.parser")
    for a in soup.find_all("a", href=True):
        full_href = urljoin(schedule_url, a["href"])
        m = re.search(r"game_id=(\d{3,8})", full_href)
        if m:
            ids.add(int(m.group(1)))
    return sorted(ids)


# --- Excel Workbook Builder ---

def write_formatted_sheet(
    wb: Workbook,
    title: str,
    table_name: str,
    headers: List[str],
    rows: List[list],
    col_formats: Optional[Dict[int, str]] = None,
    col_alignments: Optional[Dict[int, str]] = None,
):
    ws = wb.create_sheet(title=title)
    col_formats = col_formats or {}
    col_alignments = col_alignments or {}

    header_fill = PatternFill(start_color="0C2340", end_color="0C2340", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11, color="111111")

    ws.append(headers)
    for row in rows:
        ws.append(row)

    ws.row_dimensions[1].height = 24
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal=col_alignments.get(col_idx, "left"), vertical="center")

    for row_idx in range(2, len(rows) + 2):
        ws.row_dimensions[row_idx].height = 19
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = body_font
            if col_idx in col_formats:
                cell.number_format = col_formats[col_idx]
            cell.alignment = Alignment(horizontal=col_alignments.get(col_idx, "left"), vertical="center")

    if rows:
        last_col = get_column_letter(len(headers))
        last_row = len(rows) + 1
        table = Table(displayName=table_name, ref=f"A1:{last_col}{last_row}")
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(table)

    for col_idx, header in enumerate(headers, start=1):
        num_fmt = col_formats.get(col_idx)
        max_len = len(header) + 4
        for row in rows:
            cell_len = display_length(row[col_idx - 1], num_fmt) + 3
            if cell_len > max_len:
                max_len = cell_len
        ws.column_dimensions[get_column_letter(col_idx)].width = max(10, min(max_len, 45))

    ws.freeze_panes = "A2"
    ws.views.sheetView[0].showGridLines = True
    return ws


def add_penalties_per_game_chart(ws, num_rows: int, anchor: str = "K2"):
    if num_rows == 0:
        return

    chart_rows = min(num_rows, 40)
    last_row = chart_rows + 1

    chart = BarChart()
    chart.type = "bar"
    chart.style = 10
    chart.title = "Top Referees by Penalties per Game (2026-27 USPHL)"
    chart.legend = None
    chart.gapWidth = 75

    chart.x_axis.title = "Referee"
    chart.y_axis.title = "Penalties / Game"
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.y_axis.number_format = "0.00"
    chart.x_axis.scaling.orientation = "maxMin"
    chart.x_axis.crosses = "max"

    data = Reference(ws, min_col=5, min_row=1, max_row=last_row)
    categories = Reference(ws, min_col=2, min_row=2, max_row=last_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)

    if chart.series:
        chart.series[0].graphicalProperties.solidFill = "0C2340"

    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True

    chart.width = 21
    chart.height = max(10.0, round(chart_rows * 0.7 + 3.0, 1))
    ws.add_chart(chart, anchor)


def add_diverging_color_scale(
    ws,
    col_letter: str,
    num_rows: int,
    values: List[float],
    midpoint: float = 0.0,
    min_span: float = 1.0,
):
    if num_rows == 0 or not values:
        return

    max_dev = max((abs(v - midpoint) for v in values), default=min_span)
    span = max(max_dev, min_span)

    rule = ColorScaleRule(
        start_type="num",
        start_value=round(midpoint - span, 4),
        start_color="9DC3E6",
        mid_type="num",
        mid_value=midpoint,
        mid_color="FFFFFF",
        end_type="num",
        end_value=round(midpoint + span, 4),
        end_color="F4A6A6",
    )
    ws.conditional_formatting.add(f"{col_letter}2:{col_letter}{num_rows + 1}", rule)


def build_workbook(parsed_games: List[dict], output_path: str = OUTPUT_XLSX) -> str:
    # Sort deterministically by game_id since concurrent fetches finish out of order
    ordered_games = sorted(parsed_games, key=lambda g: int(g["game_id"]))

    ref_games = defaultdict(int)
    ref_calls = defaultdict(int)
    ref_pim = defaultdict(float)
    ref_infractions = defaultdict(lambda: defaultdict(lambda: {"calls": 0, "pim": 0.0}))
    ref_side = defaultdict(lambda: {"home_calls": 0, "away_calls": 0, "home_pim": 0.0, "away_pim": 0.0})

    line_games = defaultdict(int)
    line_calls = defaultdict(int)
    line_pim = defaultdict(float)
    line_side = defaultdict(lambda: {"home_calls": 0, "away_calls": 0})

    official_team_stats = defaultdict(lambda: defaultdict(lambda: {"games": 0, "calls": 0, "pim": 0.0}))

    game_crews_rows = []
    penalty_log_rows = []

    for game in ordered_games:
        league = game["league"]
        game_id = game["game_id"]
        date_str = game["date"]
        away_team = game["away_team"]
        home_team = game["home_team"]
        refs = game["referees"] or ["Unlisted"]
        lines = game["linesmen"] or ["Unlisted"]
        pens = game["penalties"]

        ref_label = " / ".join(refs)
        line_label = " / ".join(lines)
        game_total_calls = len(pens)
        game_total_pim = sum(p["minutes"] for p in pens)

        game_crews_rows.append(
            [league, game_id, date_str, away_team, home_team, ref_label, line_label, game_total_calls, fmt_num(game_total_pim)]
        )

        for r in refs:
            r_key = (league, r)
            ref_games[r_key] += 1
            official_team_stats[(league, "Referee", r)][away_team]["games"] += 1
            official_team_stats[(league, "Referee", r)][home_team]["games"] += 1

        for lm in lines:
            l_key = (league, lm)
            line_games[l_key] += 1
            official_team_stats[(league, "Linesman", lm)][away_team]["games"] += 1
            official_team_stats[(league, "Linesman", lm)][home_team]["games"] += 1

        for p in pens:
            penalty_log_rows.append(
                [
                    league, game_id, date_str, ref_label, line_label,
                    p["period"], p["team"], p["side"], p["player"],
                    fmt_num(p["minutes"]), p["infraction"], p["rule_code"], p["time"],
                ]
            )

            inf_key = (p["infraction"], p["rule_code"])
            for r in refs:
                r_key = (league, r)
                ref_calls[r_key] += 1
                ref_pim[r_key] += p["minutes"]
                ref_infractions[r_key][inf_key]["calls"] += 1
                ref_infractions[r_key][inf_key]["pim"] += p["minutes"]
                official_team_stats[(league, "Referee", r)][p["team"]]["calls"] += 1
                official_team_stats[(league, "Referee", r)][p["team"]]["pim"] += p["minutes"]
                if p["side"] == "H":
                    ref_side[r_key]["home_calls"] += 1
                    ref_side[r_key]["home_pim"] += p["minutes"]
                elif p["side"] == "V":
                    ref_side[r_key]["away_calls"] += 1
                    ref_side[r_key]["away_pim"] += p["minutes"]

            for lm in lines:
                l_key = (league, lm)
                line_calls[l_key] += 1
                line_pim[l_key] += p["minutes"]
                official_team_stats[(league, "Linesman", lm)][p["team"]]["calls"] += 1
                official_team_stats[(league, "Linesman", lm)][p["team"]]["pim"] += p["minutes"]
                if p["side"] == "H":
                    line_side[l_key]["home_calls"] += 1
                elif p["side"] == "V":
                    line_side[l_key]["away_calls"] += 1

    sorted_ref_keys = sorted(
        ref_games,
        key=lambda k: (ref_calls[k] / ref_games[k] if ref_games[k] else 0.0, ref_calls[k]),
        reverse=True,
    )
    ref_summary_rows = []
    for k in sorted_ref_keys:
        league, ref = k
        gp = ref_games[k]
        calls = ref_calls[k]
        pim = ref_pim[k]
        inf_map = ref_infractions[k]
        if inf_map and calls > 0:
            (top_inf, _), top_stats = max(inf_map.items(), key=lambda item: item[1]["calls"])
            top_calls = top_stats["calls"]
            top_pct = top_calls / calls
        else:
            top_inf, top_calls, top_pct = "", 0, 0.0

        ref_summary_rows.append(
            [league, ref, gp, calls, calls / gp if gp else 0.0, fmt_num(pim), top_inf, top_calls, top_pct]
        )

    sorted_line_keys = sorted(line_games, key=lambda k: (line_games[k], line_calls[k]), reverse=True)
    line_summary_rows = []
    for k in sorted_line_keys:
        league, lm = k
        gp = line_games[k]
        calls = line_calls[k]
        pim = line_pim[k]
        hc = line_side[k]["home_calls"]
        ac = line_side[k]["away_calls"]
        line_summary_rows.append(
            [league, lm, gp, calls, calls / gp if gp else 0.0, fmt_num(pim), hc, ac, hc - ac]
        )

    infraction_rows = []
    for k in sorted_ref_keys:
        league, ref = k
        gp = ref_games[k]
        total_calls = ref_calls[k]
        ranked = sorted(
            ref_infractions[k].items(),
            key=lambda item: (item[1]["calls"], item[1]["pim"]),
            reverse=True,
        )
        for (inf, rule), st_val in ranked:
            c = st_val["calls"]
            infraction_rows.append(
                [league, ref, inf, rule, c, c / total_calls if total_calls else 0.0, c / gp if gp else 0.0, fmt_num(st_val["pim"])]
            )

    team_rows = []
    for (league, role, official), team_map in sorted(official_team_stats.items()):
        for team, st_val in sorted(team_map.items(), key=lambda item: item[1]["calls"], reverse=True):
            gp = st_val["games"]
            team_rows.append(
                [league, role, official, team, gp, st_val["calls"], st_val["calls"] / gp if gp else 0.0, fmt_num(st_val["pim"])]
            )

    home_away_rows = []
    for k in ref_games:
        league, ref = k
        gp = ref_games[k]
        s = ref_side[k]
        hc = s["home_calls"]
        ac = s["away_calls"]
        net_c = hc - ac
        net_c_pg = net_c / gp if gp else 0.0
        tot = hc + ac
        h_pct = hc / tot if tot else 0.5
        home_away_rows.append(
            [league, ref, gp, hc, ac, net_c, net_c_pg, h_pct, fmt_num(s["home_pim"]), fmt_num(s["away_pim"]), fmt_num(s["home_pim"] - s["away_pim"])]
        )
    home_away_rows.sort(key=lambda r: (r[6], r[5]), reverse=True)

    wb = Workbook()
    wb.remove(wb.active)

    ref_ws = write_formatted_sheet(
        wb=wb,
        title="Referee Summary",
        table_name="RefereeSummaryTbl",
        headers=[
            "League", "Referee", "Games", "Total Penalties", "Penalties / Game",
            "Total PIM", "Top Infraction", "Top Infraction Calls", "Top Infraction %",
        ],
        rows=ref_summary_rows,
        col_formats={3: "#,##0", 4: "#,##0", 5: "0.00", 6: "#,##0", 8: "#,##0", 9: "0.0%"},
        col_alignments={1: "left", 2: "left", 3: "right", 4: "right", 5: "right", 6: "right", 7: "left", 8: "right", 9: "right"},
    )
    add_penalties_per_game_chart(ref_ws, len(ref_summary_rows), anchor="K2")

    write_formatted_sheet(
        wb=wb,
        title="Linesman Summary",
        table_name="LinesmanSummaryTbl",
        headers=[
            "League", "Linesman", "Games", "Total Penalties in Games",
            "Penalties / Game", "Total PIM in Games", "Home Penalties", "Away Penalties", "Net Diff (H - A)",
        ],
        rows=line_summary_rows,
        col_formats={3: "#,##0", 4: "#,##0", 5: "0.00", 6: "#,##0", 7: "#,##0", 8: "#,##0", 9: "+#,##0;-#,##0;0"},
        col_alignments={1: "left", 2: "left", 3: "right", 4: "right", 5: "right", 6: "right", 7: "right", 8: "right", 9: "right"},
    )

    write_formatted_sheet(
        wb=wb,
        title="Infraction Breakdown",
        table_name="InfractionBreakdownTbl",
        headers=["League", "Referee", "Infraction", "Rule Code", "Calls", "% of Ref Calls", "Calls / Game", "Total PIM"],
        rows=infraction_rows,
        col_formats={5: "#,##0", 6: "0.0%", 7: "0.00", 8: "#,##0"},
        col_alignments={1: "left", 2: "left", 3: "left", 4: "center", 5: "right", 6: "right", 7: "right", 8: "right"},
    )

    write_formatted_sheet(
        wb=wb,
        title="Team Splits",
        table_name="TeamSplitsTbl",
        headers=["League", "Role", "Official", "Team", "Games With Team", "Penalties Called", "Penalties / Game", "Total PIM"],
        rows=team_rows,
        col_formats={5: "#,##0", 6: "#,##0", 7: "0.00", 8: "#,##0"},
        col_alignments={1: "left", 2: "center", 3: "left", 4: "left", 5: "right", 6: "right", 7: "right", 8: "right"},
    )

    ha_ws = write_formatted_sheet(
        wb=wb,
        title="Home vs Away Splits",
        table_name="HomeAwaySplitsTbl",
        headers=[
            "League", "Referee", "Games", "Home Penalties", "Away Penalties",
            "Net Penalty Diff (H - A)", "Net Diff / Game", "Home % of Calls",
            "Home PIM", "Away PIM", "Net PIM Diff (H - A)",
        ],
        rows=home_away_rows,
        col_formats={
            3: "#,##0", 4: "#,##0", 5: "#,##0",
            6: "+#,##0;-#,##0;0", 7: "+0.00;-0.00;0.00", 8: "0.0%",
            9: "#,##0", 10: "#,##0", 11: "+#,##0;-#,##0;0",
        },
        col_alignments={i: ("left" if i in (1, 2) else "right") for i in range(1, 12)},
    )
    add_diverging_color_scale(ha_ws, "F", len(home_away_rows), [r[5] for r in home_away_rows], midpoint=0.0, min_span=1.0)
    add_diverging_color_scale(ha_ws, "G", len(home_away_rows), [r[6] for r in home_away_rows], midpoint=0.0, min_span=0.5)
    add_diverging_color_scale(ha_ws, "H", len(home_away_rows), [r[7] for r in home_away_rows], midpoint=0.5, min_span=0.05)
    add_diverging_color_scale(ha_ws, "K", len(home_away_rows), [r[10] for r in home_away_rows], midpoint=0.0, min_span=2.0)

    write_formatted_sheet(
        wb=wb,
        title="Game Crews",
        table_name="GameCrewsTbl",
        headers=["League", "Game ID", "Date", "Away Team", "Home Team", "Referees", "Linesmen", "Total Penalties", "Total PIM"],
        rows=game_crews_rows,
        col_formats={2: "0", 8: "#,##0", 9: "#,##0"},
        col_alignments={1: "left", 2: "center", 3: "left", 4: "left", 5: "left", 6: "left", 7: "left", 8: "right", 9: "right"},
    )

    write_formatted_sheet(
        wb=wb,
        title="Penalty Log",
        table_name="PenaltyLogTbl",
        headers=[
            "League", "Game ID", "Date", "Referees", "Linesmen", "Period",
            "Team", "Side", "Player", "Minutes", "Infraction", "Rule Code", "Time",
        ],
        rows=penalty_log_rows,
        col_formats={2: "0", 10: "#,##0"},
        col_alignments={
            1: "left", 2: "center", 3: "left", 4: "left", 5: "left", 6: "center",
            7: "left", 8: "center", 9: "left", 10: "right", 11: "left", 12: "center", 13: "center",
        },
    )

    wb.save(output_path)
    return output_path


# --- Concurrent Scanner with JSON Cache ---

def _fetch_and_parse_worker(
    gid: int,
    templates: List[str],
    fallback_league: str,
    thread_local: threading.local,
    created_sessions: List[requests.Session],
    sessions_lock: threading.Lock,
) -> Tuple[int, Optional[dict], bool]:
    """Worker function using one dedicated requests.Session per thread."""
    session = getattr(thread_local, "session", None)
    if session is None:
        session = _build_session()
        thread_local.session = session
        with sessions_lock:
            created_sessions.append(session)

    had_error = False
    for tpl in templates:
        url = tpl.format(game_id=gid)
        try:
            resp = fetch_url(session, url, retries=2)
            parsed, _ = parse_gamesheet_response(resp, fallback_league=fallback_league)
            if parsed is not None:
                parsed["game_id"] = gid
                return gid, parsed, False
        except requests.RequestException:
            had_error = True
            continue
        except Exception:
            continue

    return gid, None, had_error


def run_scan(
    league_jobs: List[dict],
    gamesheet_templates: Optional[List[str]] = None,
    max_consecutive_unplayed: int = MAX_CONSECUTIVE_UNPLAYED,
    enforce_season_dates: bool = True,
    season_start: date = SEASON_START_DATE,
    season_end: date = SEASON_END_DATE,
    max_workers: int = DEFAULT_MAX_WORKERS,
    use_cache: bool = True,
    cache_path: str = CACHE_JSON,
    output_path: str = OUTPUT_XLSX,
    progress_cb: Optional[Callable[[str, float], None]] = None,
) -> dict:
    """
    Download and parse USPHL PDF gamesheets concurrently using a ThreadPoolExecutor,
    skipping completed games already cached in JSON.
    """
    t0 = time.perf_counter()
    templates = gamesheet_templates or DEFAULT_GAMESHEET_TEMPLATES
    workers = max(1, min(int(max_workers), 24))

    game_cache: Dict[int, dict] = load_game_cache(cache_path) if use_cache else {}
    parsed_