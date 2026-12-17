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

VALID_PERIOD_RE = re.compile(r"^(?:[1-3]|OT\d?|SO|1st|2nd|3rd)$", flags=re.I)
CLOCK_TIME_RE = re.compile(r"^\d{1,2}:\d{2}$")
MINUTES_RE = re.compile(r"^\d{1,2}(?:\.\d{1,2})?$")
NON_NAME_RE = re.compile(
    r"\b(?:sign|signature|signoff|referee|linesman|linesmen|linesperson|coach|asst|head|manager|roster|tel|scorekeeper|timekeeper|printed|timetoscore)\b",
    flags=re.I,
)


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
    """Convert TimeToScore date formats (including MM-DD-YY and MM/DD/YYYY) into datetime.date."""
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
        "%m-%d-%y",
        "%m-%d-%Y",
        "%m/%d/%Y",
        "%m/%d/%y",
        "%Y-%m-%d",
        "%b %d, %Y",
        "%B %d, %Y",
        "%b %d %Y",
        "%B %d %Y",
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
    date_obj = game.get("date_obj")
    date_iso = date_obj.isoformat() if isinstance(date_obj, date) else (game.get("date_iso") or "")
    return {
        "game_id": int(game["game_id"]),
        "league": game.get("league", "USPHL"),
        "game_type": game.get("game_type", ""),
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
        "game_type": raw.get("game_type", ""),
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
    if not cache_path:
        return
    serialized = {
        "version": 2,
        "updated_at": datetime.utcnow().isoformat(timespec="seconds") + "Z",
        "game_count": len(cache),
        "games": {str(gid): _serialize_game_for_cache(g) for gid, g in sorted(cache.items())},
    }
    tmp_path = f"{cache_path}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(serialized, f, separators=(",", ":"))
    os.replace(tmp_path, cache_path)


def get_cache_stats(cache_path: str = CACHE_JSON) -> dict:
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


# --- Coordinate-Based TimeToScore PDF Extraction ---

def extract_pdf_items_and_text(pdf_bytes: bytes) -> Tuple[List[dict], str]:
    """
    Extract every PDF text fragment with its (page, x, y) page coordinates via pypdf's
    visitor_text hook, plus layout-preserved text for diagnostics and fallback parsing.
    """
    reader = PdfReader(io.BytesIO(pdf_bytes), strict=False)
    items: List[dict] = []
    preview_pages: List[str] = []

    for page_idx, page in enumerate(reader.pages):
        page_width = float(page.mediabox.width)
        page_height = float(page.mediabox.height)

        def visitor_body(text, cm, tm, font_dict, font_size):
            cleaned = clean_text(text)
            if not cleaned:
                return
            try:
                tx, ty = float(tm[4]), float(tm[5])
                x = tx * float(cm[0]) + ty * float(cm[2]) + float(cm[4])
                y = tx * float(cm[1]) + ty * float(cm[3]) + float(cm[5])
            except Exception:
                x, y = 0.0, 0.0
            items.append(
                {
                    "page": page_idx,
                    "x": x,
                    "y": y,
                    "page_width": page_width,
                    "page_height": page_height,
                    "text": cleaned,
                }
            )

        try:
            page.extract_text(visitor_text=visitor_body)
        except Exception:
            pass

        try:
            txt = page.extract_text(extraction_mode="layout") or ""
        except Exception:
            txt = page.extract_text() or ""
        if txt.strip():
            preview_pages.append(txt)

    return items, "\n".join(preview_pages)


def group_items_into_rows(page_items: List[dict], y_tol: float = 3.5) -> List[dict]:
    """Cluster text items sharing nearly the same y-coordinate into top-to-bottom rows."""
    if not page_items:
        return []
    ordered = sorted(page_items, key=lambda it: (-it["y"], it["x"]))
    rows: List[dict] = []

    for item in ordered:
        if rows and abs(item["y"] - rows[-1]["y"]) <= y_tol:
            rows[-1]["items"].append(item)
        else:
            rows.append({"y": item["y"], "items": [item]})

    for row in rows:
        row["items"].sort(key=lambda it: it["x"])
    return rows


def normalize_league_name(raw_league: str, full_text: str, fallback: str = "USPHL") -> str:
    combined = f"{raw_league} {full_text[:600]}".upper()
    if "NCDC" in combined:
        return "NCDC"
    if "PREMIER" in combined:
        return "USPHL Premier"
    if "ELITE" in combined:
        return "USPHL Elite"
    if "THF" in combined or "TIER 1" in combined:
        return "THF"
    return clean_text(raw_league) or fallback


def _is_valid_official_name(candidate: str) -> bool:
    name = clean_text(candidate).strip(":-., ")
    if not name or len(name) < 3:
        return False
    if NON_NAME_RE.search(name):
        return False
    if re.search(r"\d", name):
        return False
    # Reject 2-letter handwritten/stamped initials like "MM" or single short fragments like "ary"
    words = [w for w in name.split() if re.search(r"[A-Za-z]", w)]
    if len(words) < 2:
        return False
    return True


def _clean_team_value(val: str) -> str:
    cleaned = clean_text(val)
    # Strip trailing division markers if pulled from roster footer fallback
    cleaned = re.sub(r"\s+(?:NCDC|PREMIER|ELITE)$", "", cleaned, flags=re.I)
    return cleaned.strip(" :-")


def parse_header_metadata(items: List[dict], layout_text: str, fallback_league: str = "USPHL") -> dict:
    """Extract Date, League, Visitor Team, Home Team, Game Type, and Signoff status."""
    game_date = ""
    raw_league = ""
    away_team = ""
    home_team = ""
    game_type = ""

    # Filter out the bottom "Printed:" line so its timestamp is never mistaken for the game date
    clean_lines = [
        line for line in layout_text.splitlines() if not re.search(r"\bPrinted\s*:", line, flags=re.I)
    ]
    safe_text = "\n".join(clean_lines)

    # 1. Explicit header patterns from layout text
    m_date = re.search(
        r"\bDate\s*:\s*([0-9]{1,2}[-/][0-9]{1,2}[-/][0-9]{2,4}|[A-Za-z]{3,9}\.?\s+\d{1,2},?\s+\d{4})",
        safe_text,
        flags=re.I,
    )
    if m_date:
        game_date = clean_text(m_date.group(1))

    m_league = re.search(r"\bLeague\s*:\s*([^\n]+)", safe_text, flags=re.I)
    if m_league:
        raw_league = clean_text(re.split(r"\s{3,}", m_league.group(1).strip())[0])

    m_type = re.search(r"\bType\s*:\s*([A-Za-z][A-Za-z0-9 \-]*)", safe_text, flags=re.I)
    if m_type:
        game_type = clean_text(re.split(r"\s{3,}", m_type.group(1).strip())[0])

    has_signoff = bool(re.search(r"Referee\s+Signoff\s+at\s+\d", safe_text, flags=re.I))
    if not game_date:
        m_sign_date = re.search(
            r"Referee\s+Signoff\s+at\s+([0-9]{1,2}[-/][0-9]{1,2}[-/][0-9]{2,4})",
            safe_text,
            flags=re.I,
        )
        if m_sign_date:
            game_date = clean_text(m_sign_date.group(1))

    # 2. Coordinate-based extraction for Visitor Team / Home Team (handles wrapped Home Team lines)
    page0_items = [it for it in items if it["page"] == 0]
    if page0_items:
        rows = group_items_into_rows(page0_items, y_tol=4.0)
        for r_idx, row in enumerate(rows):
            row_items = row["items"]
            for i_idx, it in enumerate(row_items):
                txt = it["text"]
                low = txt.lower()

                def grab_value_for_label(label_pattern: str) -> str:
                    m_inline = re.match(label_pattern + r"\s*(.+)$", txt, flags=re.I)
                    if m_inline and m_inline.group(1).strip():
                        return m_inline.group(1).strip()
                    # Check items immediately to the right on the same row (stopping before next label)
                    right_parts = []
                    for nxt in row_items[i_idx + 1 :]:
                        if nxt["x"] - it["x"] > 260:
                            break
                        if ":" in nxt["text"] or re.match(r"^(?:Home Team|Visitor Team|Level|League|Game #|Rink|Time|Date)\b", nxt["text"], flags=re.I):
                            break
                        right_parts.append(nxt["text"])
                    if right_parts:
                        return " ".join(right_parts).strip()
                    # Check directly below on the next row (e.g., "Home Team:\nFlorida Junior Blades")
                    if r_idx + 1 < len(rows):
                        next_row = rows[r_idx + 1]
                        if 0 < (row["y"] - next_row["y"]) <= 24:
                            below_parts = [
                                b["text"]
                                for b in next_row["items"]
                                if (it["x"] - 25) <= b["x"] <= (it["x"] + 230)
                                and ":" not in b["text"]
                                and not re.match(r"^(?:No|Pos|Roster|VISITOR|HOME|Final Score)\b", b["text"], flags=re.I)
                            ]
                            if below_parts:
                                return " ".join(below_parts).strip()
                    return ""

                if not away_team and re.match(r"^Visitor\s+Team\s*:", low, flags=re.I):
                    away_team = _clean_team_value(grab_value_for_label(r"^Visitor\s+Team\s*:"))
                elif not home_team and re.match(r"^Home\s+Team\s*:", low, flags=re.I):
                    home_team = _clean_team_value(grab_value_for_label(r"^Home\s+Team\s*:"))
                elif not game_date and re.match(r"^Date\s*:", low, flags=re.I):
                    cand = grab_value_for_label(r"^Date\s*:")
                    if parse_date_to_obj(cand):
                        game_date = cand
                elif not raw_league and re.match(r"^League\s*:", low, flags=re.I):
                    raw_league = grab_value_for_label(r"^League\s*:")

    # 3. Text fallback for Visitor/Home Team if coordinates missed either
    if not away_team:
        m_v = re.search(r"Visitor\s+Team\s*:\s*([^\n]+)", safe_text, flags=re.I)
        if m_v:
            away_team = _clean_team_value(re.split(r"\s{3,}|Home\s+Team\s*:", m_v.group(1))[0])
    if not home_team:
        m_h = re.search(r"Home\s+Team\s*:\s*\n?\s*([^\n]+)", safe_text, flags=re.I)
        if m_h:
            cand_h = re.split(r"\s{3,}", m_h.group(1).strip())[0]
            if not re.match(r"^(?:No|Pos|Roster|VISITOR|HOME)$", cand_h, flags=re.I):
                home_team = _clean_team_value(cand_h)

    date_obj = parse_date_to_obj(game_date)
    league = normalize_league_name(raw_league, safe_text, fallback=fallback_league)

    return {
        "date": game_date,
        "date_obj": date_obj,
        "league": league,
        "away_team": away_team,
        "home_team": home_team,
        "game_type": game_type,
        "has_signoff": has_signoff,
    }


def parse_officials_from_coords(items: List[dict], layout_text: str) -> Tuple[List[str], List[str]]:
    """
    Extract Referee 1, Referee 2, Linesman 1, and Linesman 2 using TimeToScore's exact
    coordinate grid so blank slots (like Referee 2) and signature marks (Sign:, MM, ary)
    are never misread.
    """
    referees: List[str] = []
    linesmen: List[str] = []

    def add_official(role: str, raw_name: str):
        # Trim anything starting from Sign / Signature / next role label
        trimmed = re.split(
            r"\b(?:Sign(?:ature)?\s*:|Referee\s*[12]|Lines(?:man|person)\s*[12])\b",
            raw_name,
            maxsplit=1,
            flags=re.I,
        )[0]
        name = clean_text(trimmed).strip(" :-")
        if not _is_valid_official_name(name):
            return
        target = referees if role == "ref" else linesmen
        if name not in target:
            target.append(name)

    role_pattern = re.compile(r"^(Referee|Linesman|Linesperson)\s*([12])(?:\s*[:\-]?\s*(.*))?$", flags=re.I)

    # Pass 1: Coordinate-based matching per page
    pages = sorted({it["page"] for it in items})
    for page_idx in pages:
        page_items = [it for it in items if it["page"] == page_idx]
        rows = group_items_into_rows(page_items, y_tol=4.5)

        for row in rows:
            row_items = row["items"]
            # Build logical label anchors on this row (handles split tokens like "Referee" + "1")
            anchors = []
            idx = 0
            while idx < len(row_items):
                it = row_items[idx]
                txt = it["text"]
                m = role_pattern.match(txt)
                if m:
                    role_kind = "ref" if m.group(1).lower().startswith("ref") else "line"
                    inline_rest = (m.group(3) or "").strip()
                    anchors.append({"role": role_kind, "x": it["x"], "y": it["y"], "inline": inline_rest, "idx": idx})
                    idx += 1
                    continue

                if re.match(r"^(?:Referee|Linesman|Linesperson)$", txt, flags=re.I) and idx + 1 < len(row_items):
                    nxt = row_items[idx + 1]
                    if re.match(r"^[12]\b", nxt["text"]) and (nxt["x"] - it["x"]) < 75:
                        role_kind = "ref" if txt.lower().startswith("ref") else "line"
                        inline_rest = re.sub(r"^[12]\s*[:\-]?\s*", "", nxt["text"]).strip()
                        anchors.append({"role": role_kind, "x": it["x"], "y": it["y"], "inline": inline_rest, "idx": idx + 1})
                        idx += 2
                        continue
                idx += 1

            if not anchors:
                continue

            for a_i, anchor in enumerate(anchors):
                if anchor["inline"]:
                    add_official(anchor["role"], anchor["inline"])
                    continue

                # Determine right x-boundary: nearest "Sign:" or next official label on this row
                x_min = anchor["x"] + 25.0
                x_max = anchor["x"] + 195.0

                if a_i + 1 < len(anchors):
                    x_max = min(x_max, anchors[a_i + 1]["x"] - 3.0)

                for other in page_items:
                    if abs(other["y"] - anchor["y"]) <= 8.0 and other["x"] > anchor["x"] + 15.0:
                        if re.match(r"^Sign(?:ature)?\s*:?$", other["text"], flags=re.I) or role_pattern.match(other["text"]):
                            x_max = min(x_max, other["x"] - 2.0)

                # Collect text inside [x_min, x_max] within +/- 6.5 pts vertically of the role label
                name_parts = [
                    it["text"]
                    for it in sorted(page_items, key=lambda o: o["x"])
                    if abs(it["y"] - anchor["y"]) <= 6.5
                    and x_min <= it["x"] <= x_max
                    and not NON_NAME_RE.search(it["text"])
                ]
                if name_parts:
                    add_official(anchor["role"], " ".join(name_parts))

    # Pass 2: Layout-text fallback if either role is still empty
    if not referees or not linesmen:
        for line in layout_text.splitlines():
            for match in re.finditer(
                r"\b(Referee|Linesman|Linesperson)\s*[12]\s*[:\-]?\s*([A-Za-z][A-Za-z .'\-]+)",
                line,
                flags=re.I,
            ):
                role_kind = "ref" if match.group(1).lower().startswith("ref") else "line"
                cand = re.split(r"\s{2,}", match.group(2).strip())[0]
                add_official(role_kind, cand)

    return referees, linesmen


def _parse_penalty_row_tokens(
    row_items: List[dict],
    col_x: Dict[str, float],
    side: str,
    team_name: str,
) -> Optional[dict]:
    """Parse one row of a TimeToScore penalty table (Per | Plyr | Penalty | Min | Off | Start | On)."""
    if not row_items:
        return None

    joined = " ".join(it["text"] for it in row_items)
    if re.search(r"\b(?:Plyr|Penalty|Start|Roster|Manager|Tel|Penalties\s*-|Time To Score|Printed)\b", joined, flags=re.I):
        return None

    # Assign each text fragment to its nearest column header by x-coordinate
    buckets: Dict[str, List[str]] = defaultdict(list)
    col_names = list(col_x.keys())

    for it in row_items:
        nearest_col = min(col_names, key=lambda c: abs(it["x"] - col_x[c]))
        buckets[nearest_col].append(it["text"])

    period = clean_text(" ".join(buckets.get("per", [])))
    player = clean_text(" ".join(buckets.get("plyr", [])))
    offense_parts = list(buckets.get("penalty", []))
    min_tokens = list(buckets.get("min", []))
    off_tokens = list(buckets.get("off", []))

    # Period must be a valid hockey period (filters out logos, headers, and coach lines)
    if not VALID_PERIOD_RE.match(period):
        # Handle merged "Per Plyr" token if they landed together in "per"
        per_split = period.split()
        if len(per_split) >= 2 and VALID_PERIOD_RE.match(per_split[0]):
            period = per_split[0]
            if not player:
                player = " ".join(per_split[1:])
        else:
            return None

    # Untangle close-together Min ("2") and Off ("7:41") values regardless of x-overlap
    combined_num_time = []
    for tok in min_tokens + off_tokens:
        combined_num_time.extend(tok.split())

    minutes_val: Optional[float] = None
    clock_time = ""

    for tok in combined_num_time:
        if CLOCK_TIME_RE.match(tok) and not clock_time:
            clock_time = tok
        elif MINUTES_RE.match(tok) and minutes_val is None:
            minutes_val = float(tok)

    # Also check Start column if Off time slid slightly right
    if not clock_time:
        for tok in " ".join(buckets.get("start", [])).split():
            if CLOCK_TIME_RE.match(tok):
                clock_time = tok
                break

    # Check if a trailing minute or clock time slid into the Penalty column
    cleaned_offense_words = []
    for part in " ".join(offense_parts).split():
        if CLOCK_TIME_RE.match(part) and not clock_time:
            clock_time = part
        elif MINUTES_RE.match(part) and minutes_val is None and cleaned_offense_words:
            minutes_val = float(part)
        else:
            cleaned_offense_words.append(part)

    offense_raw = clean_text(" ".join(cleaned_offense_words))
    if not offense_raw or not re.search(r"[A-Za-z]{2,}", offense_raw):
        return None
    if minutes_val is None and not clock_time:
        return None

    infraction, rule_code = split_offense_and_rule(offense_raw)
    return {
        "period": period.upper() if period.upper().startswith(("OT", "SO")) else period,
        "side": side,
        "team": team_name,
        "player": player,
        "minutes": minutes_val if minutes_val is not None else 0.0,
        "infraction": infraction,
        "rule_code": rule_code,
        "time": clock_time,
    }


def parse_penalties_from_coords(items: List[dict], away_team: str, home_team: str) -> List[dict]:
    """
    Locate both TimeToScore penalty tables (Penalties - AWAY and Penalties - HOME) by
    their exact PDF coordinates and extract every penalty row cleanly.
    """
    penalties: List[dict] = []
    pages = sorted({it["page"] for it in items})

    for page_idx in pages:
        page_items = [it for it in items if it["page"] == page_idx]
        if not page_items:
            continue
        page_width = page_items[0]["page_width"]
        rows = group_items_into_rows(page_items, y_tol=3.5)

        # Find "Penalties - AWAY" and "Penalties - HOME" label coordinates
        away_labels = [it for it in page_items if re.search(r"Penalties\s*-\s*AWAY", it["text"], flags=re.I)]
        home_labels = [it for it in page_items if re.search(r"Penalties\s*-\s*HOME", it["text"], flags=re.I)]

        # Find every penalty table column-header row containing Per + Plyr + Penalty
        table_headers = []
        for row in rows:
            # A single PDF row could contain BOTH Away and Home column headers side-by-side!
            per_items = [it for it in row["items"] if it["text"].lower() == "per"]
            for p_it in per_items:
                # Look for Plyr, Penalty, Min, Off, Start, On to the right of this Per header
                cols = {"per": p_it["x"]}
                for cand in row["items"]:
                    if cand["x"] <= p_it["x"] or cand["x"] > p_it["x"] + (page_width * 0.62):
                        continue
                    low = cand["text"].lower()
                    if low == "plyr" and "plyr" not in cols:
                        cols["plyr"] = cand["x"]
                    elif low == "penalty" and "penalty" not in cols:
                        cols["penalty"] = cand["x"]
                    elif low in ("min", "mins", "pim") and "min" not in cols:
                        cols["min"] = cand["x"]
                    elif low == "off" and "off" not in cols:
                        cols["off"] = cand["x"]
                    elif low == "start" and "start" not in cols:
                        cols["start"] = cand["x"]
                    elif low == "on" and "on" not in cols:
                        cols["on"] = cand["x"]

                if "plyr" in cols and "penalty" in cols:
                    table_headers.append(
                        {
                            "y": row["y"],
                            "x_min": min(cols.values()) - 14.0,
                            "x_max": max(cols.values()) + 32.0,
                            "cols": cols,
                        }
                    )

        if not table_headers:
            continue

        # Assign each discovered penalty table to V (AWAY) or H (HOME)
        for th in table_headers:
            th_cx = (th["x_min"] + th["x_max"]) / 2.0
            side = ""

            if away_labels and home_labels:
                a_lbl = away_labels[0]
                h_lbl = home_labels[0]
                # Side-by-side layout: match by horizontal position
                if abs(a_lbl["x"] - h_lbl["x"]) > page_width * 0.20:
                    side = "V" if abs(th_cx - a_lbl["x"]) <= abs(th_cx - h_lbl["x"]) else "H"
                else:
                    # Vertically stacked layout: match by vertical proximity
                    side = "V" if abs(th["y"] - a_lbl["y"]) <= abs(th["y"] - h_lbl["y"]) else "H"
            elif away_labels:
                side = "V"
            elif home_labels:
                side = "H"
            else:
                side = "V" if th_cx < (page_width / 2.0) else "H"

            th["side"] = side

        # If two tables exist and both defaulted to the same side, separate left=AWAY, right=HOME
        if len(table_headers) == 2 and table_headers[0]["side"] == table_headers[1]["side"]:
            by_x = sorted(table_headers, key=lambda t: t["x_min"])
            by_x[0]["side"] = "V"
            by_x[1]["side"] = "H"

        # Extract rows below each penalty table header within its column bounds
        for th in table_headers:
            side = th["side"]
            team_name = away_team if side == "V" else home_team

            # Compute vertical floor (stop before another table header or footer below this one)
            y_floor = 0.0
            for other in table_headers:
                if other is th:
                    continue
                # Overlapping horizontally and positioned below
                if not (other["x_max"] < th["x_min"] or other["x_min"] > th["x_max"]):
                    if other["y"] < th["y"]:
                        y_floor = max(y_floor, other["y"] + 4.0)

            for it in page_items:
                if it["y"] < th["y"] - 2.0 and (th["x_min"] - 30.0) <= it["x"] <= (th["x_max"] + 30.0):
                    if re.search(r"^(?:Game\s*#|Time To Score|Printed\s*:|Game Officials)", it["text"], flags=re.I):
                        y_floor = max(y_floor, it["y"] + 2.0)

            # Collect items inside this table's bounding box
            box_items = [
                it
                for it in page_items
                if y_floor < it["y"] < (th["y"] - 2.5)
                and th["x_min"] <= it["x"] <= th["x_max"]
            ]
            box_rows = group_items_into_rows(box_items, y_tol=3.5)

            for b_row in box_rows:
                parsed_row = _parse_penalty_row_tokens(b_row["items"], th["cols"], side, team_name)
                if parsed_row is not None:
                    penalties.append(parsed_row)

    return penalties


def parse_gamesheet_response(resp: requests.Response, fallback_league: str = "USPHL") -> Tuple[Optional[dict], str]:
    """Parse a completed TimeToScore PDF (or HTML) gamesheet into structured data."""
    content_type = resp.headers.get("Content-Type", "").lower()
    is_pdf = "application/pdf" in content_type or resp.content[:5] == b"%PDF-"

    if is_pdf:
        items, layout_text = extract_pdf_items_and_text(resp.content)
    else:
        soup = BeautifulSoup(resp.text, "html.parser")
        layout_text = soup.get_text("\n")
        items = []

    if len(layout_text.strip()) < 50:
        return None, layout_text

    if re.search(r"invalid game|game not found|not been played", layout_text, flags=re.I):
        return None, layout_text

    meta = parse_header_metadata(items, layout_text, fallback_league=fallback_league)
    away_team = meta["away_team"] or "Visitor"
    home_team = meta["home_team"] or "Home"

    referees, linesmen = parse_officials_from_coords(items, layout_text)
    penalties = parse_penalties_from_coords(items, away_team, home_team)

    # A game is completed if it has a Referee Signoff, listed officials, or logged penalties
    is_completed = bool(meta["has_signoff"] or referees or linesmen or penalties)
    if not is_completed:
        return None, layout_text

    date_obj = meta["date_obj"]
    return (
        {
            "league": meta["league"],
            "game_type": meta["game_type"],
            "date": meta["date"],
            "date_iso": date_obj.isoformat() if date_obj else "",
            "date_obj": date_obj,
            "away_team": away_team,
            "home_team": home_team,
            "referees": referees,
            "linesmen": linesmen,
            "penalties": penalties,
        },
        layout_text,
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
            is_pdf = "application/pdf" in resp.headers.get("Content-Type", "").lower() or resp.content[:5] == b"%PDF-"
            if is_pdf:
                items, layout_text = extract_pdf_items_and_text(resp.content)
            else:
                soup = BeautifulSoup(resp.text, "html.parser")
                layout_text = soup.get_text("\n")
                items = []
        except Exception:
            continue

        if len(layout_text.strip()) < 40 or re.search(r"invalid game|game not found", layout_text, flags=re.I):
            continue

        meta = parse_header_metadata(items, layout_text, fallback_league="USPHL")
        if meta["date_obj"] or meta["away_team"] or meta["home_team"]:
            result = {
                "game_id": game_id,
                "date": meta["date"],
                "date_obj": meta["date_obj"],
                "league": meta["league"],
                "away_team": meta["away_team"],
                "home_team": meta["home_team"],
            }
            cache[game_id] = result
            time.sleep(PROBE_DELAY)
            return result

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

    is_pdf = "application/pdf" in resp.headers.get("Content-Type", "").lower() or resp.content[:5] == b"%PDF-"
    if is_pdf:
        items, layout_text = extract_pdf_items_and_text(resp.content)
    else:
        soup = BeautifulSoup(resp.text, "html.parser")
        layout_text = soup.get_text("\n")
        items = []

    meta = parse_header_metadata(items, layout_text)
    parsed, _ = parse_gamesheet_response(resp)
    return {
        "status_code": resp.status_code,
        "url": resp.url,
        "is_pdf": is_pdf,
        "parsed": parsed,
        "detected_date": meta["date"],
        "parsed_date_obj": str(meta["date_obj"] or ""),
        "detected_teams": f"{meta['away_team']} at {meta['home_team']}" if (meta["away_team"] or meta["home_team"]) else "",
        "text_preview": layout_text[:4000],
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
        game_type = game.get("game_type", "")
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
            [league, game_type, game_id, date_str, away_team, home_team, ref_label, line_label, game_total_calls, fmt_num(game_total_pim)]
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
        headers=["League", "Type", "Game ID", "Date", "Away Team", "Home Team", "Referees", "Linesmen", "Total Penalties", "Total PIM"],
        rows=game_crews_rows,
        col_formats={3: "0", 9: "#,##0", 10: "#,##0"},
        col_alignments={1: "left", 2: "center", 3: "center", 4: "left", 5: "left", 6: "left", 7: "left", 8: "left", 9: "right", 10: "right"},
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
    t0 = time.perf_counter()
    templates = gamesheet_templates or DEFAULT_GAMESHEET_TEMPLATES
    workers = max(1, min(int(max_workers), 24))

    game_cache: Dict[int, dict] = load_game_cache(cache_path) if use_cache else {}
    parsed_by_id: Dict[int, dict] = {}
    summary_notes: List[str] = []

    total_cache_hits = 0
    total_newly_fetched = 0
    unsaved_new_games = 0

    thread_local = threading.local()
    created_sessions: List[requests.Session] = []
    sessions_lock = threading.Lock()

    try:
        with ThreadPoolExecutor(max_workers=workers) as executor:
            for job_idx, job in enumerate(league_jobs):
                fallback_league = job["league"]
                auto_detect = bool(job.get("auto_detect_league", False))
                auto_stop = bool(job.get("auto_stop", False))
                game_ids: List[int] = []

                if job.get("schedule_url"):
                    if progress_cb:
                        progress_cb(f"[{fallback_league}] Discovering games from schedule URL...", 0.03)
                    sched_session = _build_session()
                    try:
                        game_ids = discover_game_ids_from_schedule(sched_session, job["schedule_url"])
                        summary_notes.append(f"{fallback_league}: discovered {len(game_ids)} game IDs.")
                    except Exception as exc:
                        summary_notes.append(f"{fallback_league}: failed reading schedule URL ({exc}).")
                        continue
                    finally:
                        sched_session.close()
                else:
                    start_id = int(job["start_id"])
                    end_id = int(job.get("end_id", start_id + 2500))
                    game_ids = list(range(start_id, end_id + 1))

                if not game_ids:
                    continue

                total_ids = len(game_ids)
                batch_size = max(workers * 3, 24) if auto_stop else max(workers * 5, 60)

                consecutive_unplayed = 0
                consecutive_errors = 0
                checked_count = 0
                league_parsed = 0
                league_cache_hits = 0
                league_new = 0
                skipped_out_of_season = 0
                stopped_early = False

                for batch_start in range(0, total_ids, batch_size):
                    batch_ids = game_ids[batch_start : batch_start + batch_size]
                    batch_results: Dict[int, Tuple[Optional[dict], bool, bool]] = {}
                    uncached_ids: List[int] = []

                    for gid in batch_ids:
                        if use_cache and gid in game_cache:
                            batch_results[gid] = (dict(game_cache[gid]), False, True)
                            checked_count += 1
                        else:
                            uncached_ids.append(gid)

                    if uncached_ids:
                        futures = {
                            executor.submit(
                                _fetch_and_parse_worker,
                                gid,
                                templates,
                                fallback_league,
                                thread_local,
                                created_sessions,
                                sessions_lock,
                            ): gid
                            for gid in uncached_ids
                        }

                        for future in as_completed(futures):
                            gid, parsed, had_error = future.result()
                            batch_results[gid] = (parsed, had_error, False)
                            checked_count += 1

                            if progress_cb and (checked_count % 5 == 0 or checked_count == total_ids):
                                frac = (job_idx + (checked_count / total_ids)) / max(len(league_jobs), 1)
                                progress_cb(
                                    f"[{fallback_league}] {checked_count:,}/{total_ids:,} checked "
                                    f"({league_parsed} saved, {league_cache_hits} cached, {workers} threads)...",
                                    min(frac, 0.95),
                                )

                    for gid in batch_ids:
                        parsed, had_error, from_cache = batch_results[gid]

                        if parsed is None:
                            if had_error:
                                consecutive_errors += 1
                                if consecutive_errors >= MAX_CONSECUTIVE_ERRORS:
                                    summary_notes.append(
                                        f"{fallback_league}: stopped near game_id={gid} after "
                                        f"{MAX_CONSECUTIVE_ERRORS} consecutive network errors."
                                    )
                                    stopped_early = True
                                    break
                            consecutive_unplayed += 1
                            if auto_stop and consecutive_unplayed >= max_consecutive_unplayed:
                                summary_notes.append(
                                    f"{fallback_league}: auto-stopped near game_id={gid} after "
                                    f"{max_consecutive_unplayed} consecutive unplayed games."
                                )
                                stopped_early = True
                                break
                            continue

                        consecutive_unplayed = 0
                        consecutive_errors = 0

                        if not from_cache and use_cache:
                            game_cache[gid] = dict(parsed)
                            unsaved_new_games += 1

                        if enforce_season_dates and parsed.get("date_obj"):
                            if not (season_start <= parsed["date_obj"] <= season_end):
                                skipped_out_of_season += 1
                                continue

                        if not auto_detect:
                            parsed["league"] = fallback_league

                        parsed_by_id[gid] = parsed
                        league_parsed += 1
                        if from_cache:
                            league_cache_hits += 1
                            total_cache_hits += 1
                        else:
                            league_new += 1
                            total_newly_fetched += 1

                    if use_cache and unsaved_new_games >= CACHE_FLUSH_EVERY:
                        save_game_cache(game_cache, cache_path)
                        unsaved_new_games = 0

                    if progress_cb:
                        frac = (job_idx + (checked_count / total_ids)) / max(len(league_jobs), 1)
                        progress_cb(
                            f"[{fallback_league}] {checked_count:,}/{total_ids:,} checked "
                            f"({league_parsed} completed: {league_cache_hits} cached, {league_new} new)...",
                            min(frac, 0.95),
                        )

                    if stopped_early:
                        break

                note = (
                    f"{fallback_league}: {league_parsed} completed 2026-27 games "
                    f"({league_cache_hits} from cache, {league_new} downloaded)."
                )
                if skipped_out_of_season:
                    note += f" Skipped {skipped_out_of_season} outside season dates."
                summary_notes.append(note)
    finally:
        with sessions_lock:
            for s in created_sessions:
                try:
                    s.close()
                except Exception:
                    pass
        if use_cache and unsaved_new_games > 0:
            save_game_cache(game_cache, cache_path)

    parsed_games = list(parsed_by_id.values())
    elapsed = round(time.perf_counter() - t0, 1)

    if not parsed_games:
        return {
            "parsed_count": 0,
            "cache_hits": total_cache_hits,
            "newly_fetched": total_newly_fetched,
            "elapsed_seconds": elapsed,
            "output_path": None,
            "cache_path": cache_path if use_cache else None,
            "notes": summary_notes,
        }

    if progress_cb:
        progress_cb(f"Building 7-tab Excel workbook for {len(parsed_games):,} games...", 0.98)

    saved_path = build_workbook(parsed_games, output_path=output_path)

    if progress_cb:
        progress_cb(f"Complete in {elapsed}s!", 1.0)

    return {
        "parsed_count": len(parsed_games),
        "cache_hits": total_cache_hits,
        "newly_fetched": total_newly_fetched,
        "elapsed_seconds": elapsed,
        "output_path": saved_path,
        "cache_path": cache_path if use_cache else None,
        "notes": summary_notes,
    }