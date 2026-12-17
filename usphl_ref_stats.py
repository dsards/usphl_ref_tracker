import re
import time
from collections import defaultdict
from typing import Callable, Dict, List, Optional, Tuple
from urllib.parse import urljoin
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# Default TimeToScore gamesheet URL templates (editable inside the Streamlit sidebar)
DEFAULT_GAMESHEET_TEMPLATES = [
    "https://stats.usphl.timetoscore.com/oss-scoresheet?game_id={game_id}&mode=display",
    "https://stats.usphl.timetoscore.com/generate-scorecard.php?game_id={game_id}",
]

OUTPUT_XLSX = "usphl_officials_stats_2026_27.xlsx"
MAX_CONSECUTIVE_UNPLAYED = 20
MAX_CONSECUTIVE_ERRORS = 6
REQUEST_DELAY = 0.2

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    )
}


def clean_text(value: str) -> str:
    return " ".join(str(value).split()).strip()


def split_offense_and_rule(offense_raw: str) -> Tuple[str, str]:
    """Separate trailing rule code in parentheses if present."""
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


def fetch_url(session: requests.Session, url: str, retries: int = 2) -> requests.Response:
    last_exc = None
    for attempt in range(retries):
        try:
            resp = session.get(url, headers=HEADERS, timeout=15)
            resp.raise_for_status()
            return resp
        except requests.RequestException as exc:
            last_exc = exc
            if attempt < retries - 1:
                time.sleep(0.8)
    if last_exc is not None:
        raise last_exc
    raise RuntimeError(f"Failed to fetch {url}")


def split_names(raw: str) -> List[str]:
    """Split official names separated by commas, slashes, or semicolons."""
    text = clean_text(raw)
    if not text or text.lower() in ("n/a", "none", "tbd", "-", "--"):
        return []
    parts = re.split(r"\s*(?:,|/|;|&|\band\b)\s*", text)
    results = []
    for part in parts:
        # Remove leading labels like "#1", "1:", "Ref:", etc.
        name = re.sub(r"^(?:#?\d+[:.)-]?\s*)", "", part).strip()
        if name and len(name) > 1 and name.lower() not in ("referee", "linesman", "linesmen", "official"):
            if name not in results:
                results.append(name)
    return results


def extract_officials_from_soup(soup: BeautifulSoup) -> Tuple[List[str], List[str]]:
    """Extract Referee and Linesman names from TimeToScore tables or text lines."""
    referees: List[str] = []
    linesmen: List[str] = []

    def add_unique(target: List[str], names: List[str]):
        for n in names:
            if n not in target:
                target.append(n)

    # Pass 1: Scan HTML table cells (common TimeToScore layout: label cell -> value cell)
    for tr in soup.find_all("tr"):
        cells = [clean_text(c.get_text(" ", strip=True)) for c in tr.find_all(["th", "td"], recursive=False)]
        for idx, cell in enumerate(cells):
            lower = cell.lower().rstrip(":")
            next_val = cells[idx + 1] if idx + 1 < len(cells) else ""

            if re.match(r"^referee(?:s|\s*#?\d)?$", lower):
                add_unique(referees, split_names(next_val))
            elif re.match(r"^(?:linesman|linesmen|linesperson|linespersons)(?:\s*#?\d)?$", lower):
                add_unique(linesmen, split_names(next_val))
            elif ":" in cell:
                label, val = cell.split(":", 1)
                lbl = label.strip().lower()
                if re.match(r"^referee(?:s|\s*#?\d)?$", lbl):
                    add_unique(referees, split_names(val))
                elif re.match(r"^(?:linesman|linesmen|linesperson|linespersons)(?:\s*#?\d)?$", lbl):
                    add_unique(linesmen, split_names(val))

    # Pass 2: Fallback scan across line-by-line text
    if not referees and not linesmen:
        lines = [clean_text(line) for line in soup.get_text("\n").splitlines() if clean_text(line)]
        mode = None
        stop_prefixes = (
            "scorekeeper",
            "timekeeper",
            "official scorer",
            "three stars",
            "game start",
            "game end",
            "scoring",
            "penalties",
            "shots",
            "coach",
            "attendance",
        )
        for line in lines:
            lower = line.lower()
            if re.match(r"^referee(?:s|\s*#?\d)?\s*:", lower):
                mode = "ref"
                add_unique(referees, split_names(line.split(":", 1)[1]))
                continue
            if re.match(r"^(?:linesman|linesmen|linesperson|linespersons)(?:\s*#?\d)?\s*:", lower):
                mode = "line"
                add_unique(linesmen, split_names(line.split(":", 1)[1]))
                continue
            if lower.startswith(stop_prefixes):
                mode = None
                continue
            if mode == "ref" and len(line) < 45:
                add_unique(referees, split_names(line))
            elif mode == "line" and len(line) < 45:
                add_unique(linesmen, split_names(line))

    return referees, linesmen


def extract_teams_and_date(soup: BeautifulSoup) -> Tuple[str, str, str]:
    """Extract Away Team, Home Team, and Game Date from TimeToScore headers."""
    flat_text = clean_text(soup.get_text(" ", strip=True))
    away_team = ""
    home_team = ""
    game_date = ""

    # Pattern 1: "Away at Home - Oct 18, 2026" or "Away vs Home"
    title_text = clean_text(soup.title.get_text(" ", strip=True)) if soup.title else ""
    for candidate in (title_text, flat_text[:400]):
        match = re.search(
            r"([A-Za-z0-9 .'\-&]+?)\s+(?:at|@|vs\.?)\s+([A-Za-z0-9 .'\-&]+?)(?:\s*[-|]\s*([A-Z][a-z]{2,8}\.?\s+\d{1,2},\s+\d{4}))",
            candidate,
        )
        if match:
            away_team = re.sub(r"^(?:gamesheet|scoresheet|scorecard)\s*:\s*", "", match.group(1), flags=re.I).strip()
            home_team = match.group(2).strip()
            game_date = match.group(3).strip()
            break

    # Pattern 2: Table cells labeled Visitor/Away, Home, Date
    for tr in soup.find_all("tr"):
        cells = [clean_text(c.get_text(" ", strip=True)) for c in tr.find_all(["th", "td"], recursive=False)]
        for idx, cell in enumerate(cells):
            lower = cell.lower().rstrip(":")
            val = cells[idx + 1] if idx + 1 < len(cells) else ""
            if not away_team and lower in ("visitor", "visiting", "visiting team", "away", "away team") and val:
                away_team = val
            elif not home_team and lower in ("home", "home team") and val:
                home_team = val
            elif not game_date and lower in ("date", "game date") and val:
                game_date = val

    if not game_date:
        date_match = re.search(
            r"((?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},\s+\d{4}|\d{4}-\d{2}-\d{2}|\d{1,2}/\d{1,2}/\d{2,4})",
            flat_text,
        )
        if date_match:
            game_date = date_match.group(1)

    return away_team, home_team, game_date


def parse_penalties_from_soup(soup: BeautifulSoup, away_team: str, home_team: str) -> List[dict]:
    """Parse penalties from either a combined penalty table or separate Visitor/Home penalty tables."""
    penalties: List[dict] = []

    for table in soup.find_all("table"):
        rows = table.find_all("tr")
        if len(rows) < 2:
            continue

        header_idx = None
        col_map: Dict[str, int] = {}
        side_context = ""

        for idx, tr in enumerate(rows[:4]):
            cells = [clean_text(c.get_text(" ", strip=True)).lower() for c in tr.find_all(["th", "td"], recursive=False)]
            joined = " ".join(cells)
            if "visitor" in joined or "away" in joined:
                side_context = "V"
            elif "home" in joined:
                side_context = "H"

            temp_map: Dict[str, int] = {}
            for c_i, text in enumerate(cells):
                if text in ("per", "p", "period"):
                    temp_map["period"] = c_i
                elif text in ("team", "t", "v/h"):
                    temp_map["team"] = c_i
                elif text in ("player", "#", "no", "plyr", "no.", "jersey"):
                    temp_map.setdefault("player", c_i)
                elif text in ("min", "m", "pim", "mins", "minutes", "length"):
                    temp_map["minutes"] = c_i
                elif text in ("offense", "offence", "infraction", "penalty", "call", "description"):
                    temp_map["offense"] = c_i
                elif text in ("time", "off", "off ice", "clock"):
                    temp_map.setdefault("time", c_i)

            if "offense" in temp_map and ("minutes" in temp_map or "period" in temp_map):
                header_idx = idx
                col_map = temp_map
                break

        if header_idx is None:
            continue

        for tr in rows[header_idx + 1 :]:
            cells = [clean_text(c.get_text(" ", strip=True)) for c in tr.find_all(["th", "td"], recursive=False)]
            if not cells or len(cells) <= col_map["offense"]:
                continue

            offense_raw = cells[col_map["offense"]]
            if not offense_raw or offense_raw.lower() in ("offense", "infraction", "penalty", "total", "totals"):
                continue

            period = cells[col_map["period"]] if "period" in col_map and col_map["period"] < len(cells) else ""
            player = cells[col_map["player"]] if "player" in col_map and col_map["player"] < len(cells) else ""
            clock_time = cells[col_map["time"]] if "time" in col_map and col_map["time"] < len(cells) else ""

            mins_raw = cells[col_map["minutes"]] if "minutes" in col_map and col_map["minutes"] < len(cells) else "2"
            mins_match = re.search(r"\d+(?:\.\d+)?", mins_raw)
            minutes = float(mins_match.group(0)) if mins_match else 0.0

            raw_team = cells[col_map["team"]] if "team" in col_map and col_map["team"] < len(cells) else side_context
            side = ""
            team = raw_team

            upper_team = raw_team.upper()
            if upper_team in ("V", "VIS", "VISITOR", "AWAY"):
                side = "V"
                team = away_team or "Visitor"
            elif upper_team in ("H", "HOME"):
                side = "H"
                team = home_team or "Home"
            elif away_team and away_team.lower() in raw_team.lower():
                side = "V"
                team = away_team
            elif home_team and home_team.lower() in raw_team.lower():
                side = "H"
                team = home_team
            elif side_context in ("V", "H"):
                side = side_context
                team = away_team if side == "V" else home_team

            infraction, rule_code = split_offense_and_rule(offense_raw)
            penalties.append(
                {
                    "period": period,
                    "side": side,
                    "team": team,
                    "player": player,
                    "minutes": minutes,
                    "infraction": infraction,
                    "rule_code": rule_code,
                    "time": clock_time,
                }
            )

    return penalties


def parse_gamesheet_json(payload: dict) -> Optional[dict]:
    """Parse TimeToScore JSON game payloads if the endpoint returns JSON."""
    if not isinstance(payload, dict):
        return None

    away_team = clean_text(
        payload.get("away_team")
        or payload.get("visitor_name")
        or payload.get("away_name")
        or (payload.get("away", {}) or {}).get("name", "")
    )
    home_team = clean_text(
        payload.get("home_team")
        or payload.get("home_name")
        or (payload.get("home", {}) or {}).get("name", "")
    )
    game_date = clean_text(payload.get("date") or payload.get("game_date") or "")

    referees: List[str] = []
    linesmen: List[str] = []

    officials = payload.get("officials") or payload.get("game_officials") or {}
    if isinstance(officials, dict):
        for key, val in officials.items():
            k = key.lower()
            names = val if isinstance(val, list) else split_names(str(val))
            if "ref" in k:
                for n in names:
                    if clean_text(n) and clean_text(n) not in referees:
                        referees.append(clean_text(n))
            elif "line" in k:
                for n in names:
                    if clean_text(n) and clean_text(n) not in linesmen:
                        linesmen.append(clean_text(n))
    elif isinstance(officials, list):
        for item in officials:
            if not isinstance(item, dict):
                continue
            role = str(item.get("role") or item.get("position") or "").lower()
            name = clean_text(item.get("name") or f"{item.get('first_name', '')} {item.get('last_name', '')}")
            if not name:
                continue
            if "ref" in role and name not in referees:
                referees.append(name)
            elif "line" in role and name not in linesmen:
                linesmen.append(name)

    raw_penalties = payload.get("penalties") or []
    penalties = []
    if isinstance(raw_penalties, list):
        for p in raw_penalties:
            if not isinstance(p, dict):
                continue
            offense_raw = str(p.get("infraction") or p.get("offense") or p.get("description") or "")
            if not offense_raw:
                continue
            infraction, rule_code = split_offense_and_rule(offense_raw)
            side_raw = str(p.get("side") or p.get("home_away") or "").upper()
            side = "H" if side_raw.startswith("H") else ("V" if side_raw.startswith(("V", "A")) else "")
            team = clean_text(p.get("team") or (home_team if side == "H" else away_team))
            try:
                minutes = float(p.get("minutes") or p.get("pim") or 0)
            except (TypeError, ValueError):
                minutes = 0.0
            penalties.append(
                {
                    "period": clean_text(p.get("period") or ""),
                    "side": side,
                    "team": team,
                    "player": clean_text(p.get("player") or p.get("player_name") or ""),
                    "minutes": minutes,
                    "infraction": infraction,
                    "rule_code": rule_code or clean_text(p.get("rule") or ""),
                    "time": clean_text(p.get("time") or ""),
                }
            )

    if not away_team and not home_team and not penalties and not referees:
        return None

    return {
        "date": game_date,
        "away_team": away_team,
        "home_team": home_team,
        "referees": referees,
        "linesmen": linesmen,
        "penalties": penalties,
    }


def parse_gamesheet_response(resp: requests.Response) -> Optional[dict]:
    """Parse either JSON or HTML gamesheet content."""
    content_type = resp.headers.get("Content-Type", "").lower()
    if "application/json" in content_type or resp.text.lstrip().startswith("{"):
        try:
            return parse_gamesheet_json(resp.json())
        except ValueError:
            pass

    soup = BeautifulSoup(resp.text, "html.parser")
    flat_text = clean_text(soup.get_text(" ", strip=True))
    if len(flat_text) < 80:
        return None

    # Skip clearly unplayed / invalid gamesheets
    if re.search(r"invalid game|game not found|not been played|no game data", flat_text, flags=re.I):
        return None

    away_team, home_team, game_date = extract_teams_and_date(soup)
    referees, linesmen = extract_officials_from_soup(soup)
    penalties = parse_penalties_from_soup(soup, away_team, home_team)

    # Require at least teams + either officials or penalties to count as completed
    if not (away_team or home_team):
        return None
    if not referees and not linesmen and not penalties:
        return None

    return {
        "date": game_date,
        "away_team": away_team or "Visitor",
        "home_team": home_team or "Home",
        "referees": referees,
        "linesmen": linesmen,
        "penalties": penalties,
    }


def test_single_gamesheet(url: str) -> dict:
    """Fetch and parse one live USPHL gamesheet URL for quick diagnostics in Streamlit."""
    session = requests.Session()
    resp = fetch_url(session, url)
    parsed = parse_gamesheet_response(resp)
    soup = BeautifulSoup(resp.text, "html.parser")
    snippet = clean_text(soup.get_text(" ", strip=True))[:600]
    return {
        "status_code": resp.status_code,
        "url": resp.url,
        "parsed": parsed,
        "text_preview": snippet,
    }


def discover_game_ids_from_schedule(session: requests.Session, schedule_url: str) -> List[int]:
    """Extract unique numeric game_id values from a TimeToScore schedule page or JSON."""
    resp = fetch_url(session, schedule_url)
    ids = set()

    # Search raw HTML/JSON for game_id query params or JSON fields
    for match in re.finditer(r"(?:game_id|gameId)[\"'=:\s]+(\d{3,8})", resp.text):
        ids.add(int(match.group(1)))

    # Also check anchor links explicitly
    soup = BeautifulSoup(resp.text, "html.parser")
    for a in soup.find_all("a", href=True):
        full_href = urljoin(schedule_url, a["href"])
        m = re.search(r"game_id=(\d{3,8})", full_href)
        if m:
            ids.add(int(m.group(1)))

    return sorted(ids)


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

    chart_rows = min(num_rows, 40)  # Keep chart readable across large USPHL official pools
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
        start_color="9DC3E6",  # Blue: more calls on Away team
        mid_type="num",
        mid_value=midpoint,
        mid_color="FFFFFF",
        end_type="num",
        end_value=round(midpoint + span, 4),
        end_color="F4A6A6",    # Coral: more calls on Home team
    )
    ws.conditional_formatting.add(f"{col_letter}2:{col_letter}{num_rows + 1}", rule)


def build_workbook(parsed_games: List[dict], output_path: str = OUTPUT_XLSX) -> str:
    """Aggregate parsed USPHL games (Premier & NCDC) and export the 7-tab Excel workbook."""
    ref_games = defaultdict(int)
    ref_calls = defaultdict(int)
    ref_pim = defaultdict(float)
    ref_infractions = defaultdict(lambda: defaultdict(lambda: {"calls": 0, "pim": 0.0}))
    ref_side = defaultdict(lambda: {"home_calls": 0, "away_calls": 0, "home_pim": 0.0, "away_pim": 0.0})

    line_games = defaultdict(int)
    line_calls = defaultdict(int)
    line_pim = defaultdict(float)
    line_side = defaultdict(lambda: {"home_calls": 0, "away_calls": 0})

    # (league, role, official) -> team -> stats
    official_team_stats = defaultdict(lambda: defaultdict(lambda: {"games": 0, "calls": 0, "pim": 0.0}))

    game_crews_rows = []
    penalty_log_rows = []

    for game in parsed_games:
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
                    league,
                    game_id,
                    date_str,
                    ref_label,
                    line_label,
                    p["period"],
                    p["team"],
                    p["side"],
                    p["player"],
                    fmt_num(p["minutes"]),
                    p["infraction"],
                    p["rule_code"],
                    p["time"],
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

    # 1. Referee Summary rows sorted by Penalties / Game descending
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

    # 2. Linesman Summary rows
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

    # 3. Infraction Breakdown rows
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

    # 4. Team Splits rows (both Referees and Linesmen)
    team_rows = []
    for (league, role, official), team_map in sorted(official_team_stats.items()):
        for team, st_val in sorted(team_map.items(), key=lambda item: item[1]["calls"], reverse=True):
            gp = st_val["games"]
            team_rows.append(
                [league, role, official, team, gp, st_val["calls"], st_val["calls"] / gp if gp else 0.0, fmt_num(st_val["pim"])]
            )

    # 5. Home vs Away Splits rows (Referees)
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

    # Build Excel workbook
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


def run_scan(
    league_jobs: List[dict],
    gamesheet_templates: Optional[List[str]] = None,
    max_consecutive_unplayed: int = MAX_CONSECUTIVE_UNPLAYED,
    output_path: str = OUTPUT_XLSX,
    progress_cb: Optional[Callable[[str, float], None]] = None,
) -> dict:
    """
    Scan completed gamesheets for one or more USPHL leagues (Premier / NCDC).

    Each item in league_jobs supports:
      - {"league": "USPHL Premier", "schedule_url": "..."}  OR
      - {"league": "NCDC", "start_id": 100000, "end_id": 102000}
    """
    templates = gamesheet_templates or DEFAULT_GAMESHEET_TEMPLATES
    session = requests.Session()
    parsed_games: List[dict] = []
    summary_notes: List[str] = []

    for job_idx, job in enumerate(league_jobs):
        league = job["league"]
        game_ids: List[int] = []
        auto_stop = False

        if job.get("schedule_url"):
            if progress_cb:
                progress_cb(f"[{league}] Discovering games from schedule URL...", 0.05)
            try:
                game_ids = discover_game_ids_from_schedule(session, job["schedule_url"])
                summary_notes.append(f"{league}: discovered {len(game_ids)} game IDs from schedule URL.")
            except Exception as exc:
                summary_notes.append(f"{league}: failed reading schedule URL ({exc}).")
                continue
        else:
            start_id = int(job["start_id"])
            end_id = int(job.get("end_id", start_id + 2500))
            game_ids = list(range(start_id, end_id + 1))
            auto_stop = True

        consecutive_unplayed = 0
        consecutive_errors = 0
        league_parsed = 0
        total_ids = max(len(game_ids), 1)

        for idx, gid in enumerate(game_ids):
            if progress_cb and idx % 3 == 0:
                frac = (job_idx + (idx / total_ids)) / max(len(league_jobs), 1)
                progress_cb(
                    f"[{league}] Scanning game_id={gid} ({league_parsed} completed found)...",
                    min(frac, 0.95),
                )

            parsed = None
            had_error = False

            for tpl in templates:
                url = tpl.format(game_id=gid)
                try:
                    resp = fetch_url(session, url)
                    consecutive_errors = 0
                    parsed = parse_gamesheet_response(resp)
                    if parsed:
                        break
                except requests.RequestException:
                    had_error = True
                    continue

            if parsed is None:
                if had_error:
                    consecutive_errors += 1
                    if consecutive_errors >= MAX_CONSECUTIVE_ERRORS:
                        summary_notes.append(
                            f"{league}: stopped at game_id={gid} after {MAX_CONSECUTIVE_ERRORS} consecutive network errors."
                        )
                        break
                consecutive_unplayed += 1
                if auto_stop and consecutive_unplayed >= max_consecutive_unplayed:
                    summary_notes.append(
                        f"{league}: auto-stopped at game_id={gid} after {max_consecutive_unplayed} consecutive unplayed games."
                    )
                    break
                time.sleep(REQUEST_DELAY)
                continue

            consecutive_unplayed = 0
            league_parsed += 1
            parsed["league"] = league
            parsed["game_id"] = gid
            parsed_games.append(parsed)
            time.sleep(REQUEST_DELAY)

        summary_notes.append(f"{league}: parsed {league_parsed} completed gamesheets.")

    if not parsed_games:
        return {"parsed_count": 0, "output_path": None, "notes": summary_notes}

    if progress_cb:
        progress_cb("Building 7-tab Excel workbook...", 0.98)

    saved_path = build_workbook(parsed_games, output_path=output_path)

    if progress_cb:
        progress_cb("Complete!", 1.0)

    return {
        "parsed_count": len(parsed_games),
        "output_path": saved_path,
        "notes": summary_notes,
    }