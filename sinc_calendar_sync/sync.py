import re
from dataclasses import dataclass
from datetime import datetime
from typing import Dict, List, Optional, Sequence, Set, Tuple

from bs4 import BeautifulSoup

import openpyxl
import requests


MONTHS_RU: Dict[str, int] = {
    "января": 1,
    "февраля": 2,
    "марта": 3,
    "апреля": 4,
    "мая": 5,
    "июня": 6,
    "июля": 7,
    "августа": 8,
    "сентября": 9,
    "октября": 10,
    "ноября": 11,
    "декабря": 12,
}

DT_RE = re.compile(
    r"(?P<d1>\d{1,2}) (?P<m1>[а-я]+) (?P<y1>\d{4}) (?P<t1>\d{2}:\d{2})\s+"
    r"(?P<d2>\d{1,2}) (?P<m2>[а-я]+) (?P<y2>\d{4}) (?P<t2>\d{2}:\d{2})",
    re.IGNORECASE,
)


@dataclass(frozen=True)
class Event:
    title: str
    start: datetime
    end: datetime
    description: str


def _parse_ru_dt(day: str, mon: str, year: str, time_: str) -> datetime:
    mon_i = MONTHS_RU[mon.lower()]
    h, m = map(int, time_.split(":"))
    return datetime(int(year), mon_i, int(day), h, m)


def parse_yandex_export_text(text: str) -> List[Event]:
    """
    Parses Yandex Calendar `export/html.xml` response HTML.

    Despite the *.xml extension, the endpoint returns an HTML page that becomes
    a list of `<div class="b-content-event">` blocks.
    """
    soup = BeautifulSoup(text, "html.parser")
    events: List[Event] = []

    for ev in soup.select("div.b-content-event"):
        title_el = ev.select_one("h1")
        time_spans = ev.select("div.e-time span")
        desc_el = ev.select_one("div.e-description")

        if not title_el or len(time_spans) < 2:
            continue

        title = title_el.get_text(strip=True)
        start_raw = time_spans[0].get_text(" ", strip=True)
        end_raw = time_spans[1].get_text(" ", strip=True)
        desc = (desc_el.get_text("\n", strip=True) if desc_el else "").strip()

        m1 = DT_RE.search(f"{start_raw} {end_raw}")
        if not m1:
            continue

        start = _parse_ru_dt(m1["d1"], m1["m1"], m1["y1"], m1["t1"])
        end = _parse_ru_dt(m1["d2"], m1["m2"], m1["y2"], m1["t2"])
        events.append(Event(title=title, start=start, end=end, description=desc))

    return events


def _event_key(e: Event) -> str:
    return f"{e.start.isoformat()}|{e.end.isoformat()}|{e.title}"


def _minutes_between(a: datetime, b: datetime) -> int:
    return int(round((b - a).total_seconds() / 60.0))


def _norm_header(s: str) -> str:
    # Normalize for Excel headers that might contain line breaks, multiple spaces, etc.
    return re.sub(r"\s+", " ", s.strip().lower())


def _find_header_row(ws, required_headers: Sequence[str], max_scan_rows: int = 80) -> int:
    req_norm = {_norm_header(h) for h in required_headers}
    max_col = max(ws.max_column, 1)
    for r in range(1, max_scan_rows + 1):
        vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
        present = {
            _norm_header(str(v)) for v in vals if v not in (None, "") and str(v).strip()
        }
        if req_norm.issubset(present):
            return r
    raise RuntimeError(f"Header row not found (required={list(required_headers)})")


def _build_col_map(ws, header_row: int) -> Dict[str, int]:
    col_map: Dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(header_row, c).value
        if v not in (None, "") and str(v).strip():
            col_map[_norm_header(str(v))] = c
    return col_map


def _ensure_column(ws, header_row: int, col_map: Dict[str, int], header: str) -> int:
    key = _norm_header(header)
    if key in col_map:
        return col_map[key]
    new_c = ws.max_column + 1
    ws.cell(header_row, new_c).value = header
    col_map[key] = new_c
    return new_c


def _get_cell(ws, row: int, col: int):
    return ws.cell(row, col)

def _load_reference_sets(wb) -> Dict[str, Set[str]]:
    """
    Loads allowed values from the `Справочник` sheet if present.

    Expected columns (as in your screenshot):
      A: Процесс
      B: Тип активности
      C: БЮ
      D: Регулярность
      E: Автоматизация
      F: Приоритет
      H: ФИО
    """
    if "Справочник" not in wb.sheetnames:
        return {}
    ws = wb["Справочник"]

    def col_values(col_idx: int) -> Set[str]:
        out: Set[str] = set()
        for r in range(2, ws.max_row + 1):
            v = ws.cell(r, col_idx).value
            if v is None:
                continue
            s = str(v).strip()
            if s:
                out.add(s)
        return out

    return {
        "process": col_values(1),
        "activity": col_values(2),
        "bu": col_values(3),
        "regularity": col_values(4),
        "automation": col_values(5),
        "priority": col_values(6),
        "fio": col_values(8),
    }


def _contains_video_link(text: str) -> bool:
    t = text.lower()
    return any(
        x in t
        for x in (
            "telemost",
            "zoom.us",
            "meet.google",
            "teams.microsoft",
            "webex",
            "ссылка на видеовстречу",
            "ссылка на встречу",
        )
    )


def _pick_first_match(text: str, candidates: Set[str]) -> Optional[str]:
    """
    Try to find a candidate as a whole token (case-insensitive) in text.
    Prefers longer candidates to avoid partial matches.
    """
    if not candidates:
        return None
    t = text.lower()
    for cand in sorted(candidates, key=lambda s: (-len(s), s.lower())):
        c = cand.lower()
        if not c:
            continue
        # Word boundary works poorly for Cyrillic abbreviations like "ДШ", so use
        # a whitespace/punctuation boundary approximation.
        if re.search(rf"(^|[^0-9a-zа-яё]){re.escape(c)}([^0-9a-zа-яё]|$)", t, re.I):
            return cand
    return None


def _classify_process(text: str, allowed: Set[str]) -> str:
    t = text.lower()
    # Hand-tuned rules first (more reliable than raw substring).
    rules: List[Tuple[re.Pattern[str], str]] = [
        (re.compile(r"m&a|merger|acquisition", re.I), "Стратегия"),
        (re.compile(r"\bпгк\b", re.I), "ПГК"),
        (re.compile(r"ребюджет|бюджет", re.I), "Бюджет"),
        (re.compile(r"ежемесячн.*прогноз|прогноз", re.I), "Ежемесячный прогноз"),
        (re.compile(r"стратег|спо", re.I), "Стратегия"),
        (re.compile(r"администр", re.I), "Администрирование"),
    ]
    for rx, val in rules:
        if not rx.search(t):
            continue
        if not allowed:
            return val
        if val in allowed:
            return val
        # Handle known typo in the reference sheet: "Статегия"
        if val == "Стратегия" and "Статегия" in allowed:
            return "Статегия"
    # Fallback: if any process name is explicitly mentioned.
    m = _pick_first_match(text, allowed)
    if m:
        return m
    return "Ad-hoc"


def _classify_bu(text: str, allowed: Set[str]) -> str:
    # Synonyms first
    syn: List[Tuple[re.Pattern[str], str]] = [
        (re.compile(r"фокс", re.I), "Фоксфорд"),
        (re.compile(r"алго", re.I), "Алгоритмика"),
        (re.compile(r"\bb2g\b", re.I), "B2G"),
        (re.compile(r"\bспо\b", re.I), "СПО"),
        (re.compile(r"маркет", re.I), "Маркетинг"),
    ]
    for rx, val in syn:
        if rx.search(text) and (not allowed or val in allowed):
            return val
    m = _pick_first_match(text, allowed)
    if m:
        return m
    # If we must fill from the справочник, use a safe default.
    if not allowed:
        return ""
    return "Прочее" if "Прочее" in allowed else sorted(allowed)[0]


def _fmt_date_ddmmyyyy(d: datetime) -> str:
    return d.strftime("%d/%m/%Y")

def _to_int_minutes(v) -> Optional[int]:
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return int(v)
    s = str(v).strip()
    if not s:
        return None
    try:
        return int(float(s.replace(",", ".")))
    except ValueError:
        return None


def sync_calendar_to_excel(
    *,
    url: str,
    xlsx_path: str,
    sheet_name: str = "Time Tracking",
    fio: str = "Даша Мысина",
    timeout_s: int = 30,
) -> Dict[str, int]:
    """
    Fetches calendar export from `url`, parses events and upserts rows into `xlsx_path`.

    Returns stats dict: {"events": N, "inserted": X, "updated": Y}
    """
    resp = requests.get(url, timeout=timeout_s)
    resp.raise_for_status()
    events = parse_yandex_export_text(resp.text)

    wb = openpyxl.load_workbook(xlsx_path)
    if sheet_name not in wb.sheetnames:
        raise RuntimeError(f"Sheet not found: {sheet_name!r}. Available: {wb.sheetnames}")
    ws = wb[sheet_name]
    ref = _load_reference_sets(wb)

    required_headers = [
        "Дата",
        "ФИО",
        "Процесс",
        "Тип активности",
        "БЮ",
        "Описание задачи",
        "Регулярность",
        "Автоматизация",
        "Запланированное кол-во минут",
        "Реальное кол-во минут",
    ]

    header_row = _find_header_row(ws, required_headers)
    col_map = _build_col_map(ws, header_row)

    def col(name: str) -> int:
        k = _norm_header(name)
        if k not in col_map:
            raise RuntimeError(f"Column not found: {name!r}")
        return col_map[k]

    # Build an index of existing rows to avoid duplicates without adding new columns.
    # Key: (date_str, fio, title, planned_minutes)
    existing: Dict[Tuple[str, str, str, int], int] = {}
    date_c = col("Дата")
    fio_c = col("ФИО")
    title_c = col("Описание задачи")
    planned_c = col("Запланированное кол-во минут")
    for r in range(header_row + 1, ws.max_row + 1):
        d = ws.cell(r, date_c).value
        f = ws.cell(r, fio_c).value
        t = ws.cell(r, title_c).value
        p = _to_int_minutes(ws.cell(r, planned_c).value)
        if d is None or f is None or t is None or p is None:
            continue
        key = (str(d).strip(), str(f).strip(), str(t).strip(), int(p))
        # Keep the first occurrence (if duplicates already exist).
        existing.setdefault(key, r)

    inserted = 0
    updated = 0

    for e in events:
        planned = _minutes_between(e.start, e.end)
        full_text = f"{e.title}\n{e.description}"
        date_str = _fmt_date_ddmmyyyy(e.start)
        key = (date_str, fio, e.title, planned)
        r = existing.get(key)
        if r is None:
            r = ws.max_row + 1
            existing[key] = r
            inserted += 1
        else:
            updated += 1

        process_allowed = ref.get("process", set())
        bu_allowed = ref.get("bu", set())
        activity_allowed = ref.get("activity", set())

        process = _classify_process(full_text, process_allowed)
        bu = _classify_bu(full_text, bu_allowed)
        activity = "Встреча" if _contains_video_link(full_text) else "Обработка данных"
        if activity_allowed and activity not in activity_allowed:
            # If the справочник doesn't contain the expected value, fall back.
            activity = "Встреча" if "Встреча" in activity_allowed else sorted(activity_allowed)[0]

        _get_cell(ws, r, col("Дата")).value = date_str
        _get_cell(ws, r, col("ФИО")).value = fio
        _get_cell(ws, r, col("Процесс")).value = process
        _get_cell(ws, r, col("Тип активности")).value = activity
        _get_cell(ws, r, col("БЮ")).value = bu
        _get_cell(ws, r, col("Описание задачи")).value = e.title
        _get_cell(ws, r, col("Регулярность")).value = "Ad-hoc"
        _get_cell(ws, r, col("Автоматизация")).value = "Ручная"
        _get_cell(ws, r, col("Запланированное кол-во минут")).value = planned
        _get_cell(ws, r, col("Реальное кол-во минут")).value = planned

    wb.save(xlsx_path)

    return {"events": len(events), "inserted": inserted, "updated": updated}

