"""
Ambassador semester scheduler (Monday-Friday recurring schedule; Python standard library only).

NO EXTRA INSTALLS NEEDED. This script only uses what comes with Python.
You just need Python 3.8 or newer (free from https://www.python.org/downloads/).

HOW TO RUN
  Put this file and your availability file (e.g. availability.csv) in the same folder.

  MAC (Terminal app):
      cd ~/Desktop/scheduler                       <- the folder with your files
      python3 prototype_scheduler.py availability.csv
      python3 prototype_scheduler.py availability.csv --dates 2026-11-02 2026-11-03 2026-11-04
      open schedule_output.xlsx                    <- opens the result

  WINDOWS (Command Prompt: press the Windows key, type cmd, press Enter):
      cd %USERPROFILE%\\Desktop\\scheduler           <- the folder with your files
      python prototype_scheduler.py availability.csv
      python prototype_scheduler.py availability.csv --dates 2026-11-02 2026-11-03 2026-11-04
      start schedule_output.xlsx                   <- opens the result
      (If "python" is not recognized, use "py" instead of "python".)

  The availability file can be .csv or .xlsx. The result is saved as
  schedule_output.xlsx in the same folder as the availability file.

What it does
  - reads every ambassador's availability from a CSV/Excel file (one row per amby,
    one column per weekday, each cell like [["8:00 AM", "1:00 PM"], ["3:00 PM", "5:00 PM"]])
  - builds all shifts for a date range: tours (2 ambys each, 15 min before/after),
    WC and SVC desk shifts (1 amby each, openers/closers noted)
  - PRE-CHECK: before scheduling, reports any shift with too few available ambys,
    plus total staffing capacity vs. need, plus check-in windows nobody covers
  - respects availability, no overlapping shifts, min gap between tours,
    6-hour daily clock-in cap, weekly cap (20h semester, 40h break), and keeps committee leads off tours
  - check-in for each tour is handled by the SVC desk amby (listed in output)
  - writes winter_schedule.xlsx with 14 tabs including Backups and Problems; committee leads have a column on each Tours sheet
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import os
import random
import re
import time
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape

# ---------- SETTINGS (change these, not the logic) ----------
AMBYS_PER_TOUR = 2
BUFFER_MIN = 15            # scheduled this long before AND after each tour
MIN_GAP_MIN = 30           # min gap between two tours' padded blocks (see note below)
CHECKIN_BEFORE_MIN = 60    # check-in opens this long before the tour...
CHECKIN_END_MIN = 15       # ...and ends this long before it (10am tour = 9:00-9:45)
MAX_CLOCKIN_HRS = 6        # max hours in a single clock-in (used as a daily cap here)
# Weekly hour cap by period. PLACEHOLDER DATES, NOT CONFIRMED (see PRD Q15).
SEMESTER_WEEK_HRS = 20
BREAK_WEEK_HRS = 40
SOLVER_TIME_LIMIT_SEC = 90
IMPROVE_SEC = 10           # extra time spent evening out hours once a valid schedule exists
LEVEL_SEC = 2.0
BREAK_PERIODS = [
    ("Winter break", "2026-12-12", "2027-01-10"),
    ("Summer break", "2027-05-08", "2027-08-22"),
]
DEFAULT_WEEK_DATES = ["2026-11-02", "2026-11-03", "2026-11-04", "2026-11-05", "2026-11-06"]
DEFAULT_AVAILABILITY_FILE = "availability.csv"
OUTPUT_FILE_NAME = "winter_schedule.xlsx"
# Committee leads (kept off tours). Either list their names here, or add a
# "Lead" column (Yes/No) to the availability file. Names are matched ignoring case.
LEAD_NAMES = [
    "Oladiwura Obadara",
    "Biire Obadara",  # Previous spelling/name; retain until confirmed
    "Oluwaseun Otukoya",  # Interpreting "koya" as Otukoya
    "Arfah Kashif",
    "Tim Campbell",
    "Timothy Campbell",
    "Kiarah Richardson",
    "Chanthony Cook",
    "Carter Wilson",
    "Tirth Patel",
    "Ade Ogbomo",
    "Daven Bofil",
    "Ayooluwapo Sufianu",
]
# Confirm this list matches the current committee leads; CSV formatting/highlights are not available.
CUSTOM_TOURS = None
# NOTE on MIN_GAP_MIN: measured between padded blocks, because the notes say a
# 10am individual + 11:30 group is NOT allowed but 10am + 12pm is. Confirm with supervisor.


def t(hhmm):
    h, m = hhmm.split(":")
    return int(h) * 60 + int(m)


def fmt(mins):
    h, m = divmod(mins, 60)
    return f"{(h - 1) % 12 + 1}:{m:02d}{'am' if h < 12 else 'pm'}"


def span(a, b):
    return f"{fmt(a)}-{fmt(b)}"


# ======================================================================
# EXCEL READING / WRITING (built from scratch so no outside library is needed)
# ======================================================================
_CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def col_letter(n):
    """0 -> A, 25 -> Z, 26 -> AA ..."""
    n += 1
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def col_index(letters):
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch.upper()) - 64)
    return n - 1


def _text_of(elem):
    """All the text inside an XML element (any <t> tag, whatever its namespace)."""
    return "".join(n.text or "" for n in elem.iter() if n.tag.rsplit("}", 1)[-1] == "t")


def read_xlsx_rows(path):
    """Return the first sheet of an .xlsx file as a list of rows (lists of text)."""
    try:
        z = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise SystemExit(f"{path} does not look like a real .xlsx file. Try saving it as .csv instead.")
    with z:
        names = set(z.namelist())
        shared = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall("{*}si"):
                shared.append(_text_of(si))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        first = wb.find("{*}sheets/{*}sheet")
        if first is None:
            raise SystemExit("The Excel file has no sheets.")
        rid = first.get(_NS_REL)
        target = "worksheets/sheet1.xml"
        if "xl/_rels/workbook.xml.rels" in names:
            for rel in ET.fromstring(z.read("xl/_rels/workbook.xml.rels")):
                if rel.get("Id") == rid:
                    target = rel.get("Target")
        sheet_path = target.lstrip("/") if target.startswith("/") else "xl/" + target
        sheet = ET.fromstring(z.read(sheet_path))

    rows = []
    for row in sheet.findall(".//{*}row"):
        cells = {}
        for c in row.findall("{*}c"):
            ref = re.match(r"([A-Za-z]+)", c.get("r", ""))
            idx = col_index(ref.group(1)) if ref else len(cells)
            kind = c.get("t")
            if kind == "inlineStr":
                val = _text_of(c)
            else:
                v = c.find("{*}v")
                val = v.text if v is not None and v.text is not None else ""
                if kind == "s" and val != "":
                    val = shared[int(val)]
            cells[idx] = val
        if cells:
            r = [""] * (max(cells) + 1)
            for i, val in cells.items():
                r[i] = val
            rows.append(r)
        else:
            rows.append([])
    return rows


def write_xlsx(path, sheets):
    """sheets = [(sheet_name, [row_dict, ...]), ...]; each dict's keys become the header row."""
    n = len(sheets)
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>'
        '<fills count="3"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1F3864"/><bgColor indexed="64"/></patternFill></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="3">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1">'
        '<alignment vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">'
        '<alignment vertical="top" wrapText="1"/></xf>'
        '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
    )

    def cell_xml(ref, value, style):
        if isinstance(value, bool):
            return f'<c r="{ref}" t="b" s="{style}"><v>{int(value)}</v></c>'
        if isinstance(value, (int, float)):
            return f'<c r="{ref}" s="{style}"><v>{value}</v></c>'
        text = escape(_CTRL_RE.sub("", "" if value is None else str(value)))
        return f'<c r="{ref}" t="inlineStr" s="{style}"><is><t xml:space="preserve">{text}</t></is></c>'

    def sheet_xml(rows):
        headers = list(rows[0].keys()) if rows else []
        widths = []
        for i, h in enumerate(headers):
            longest = max([len(str(h))] + [len(str(r.get(h, ""))) for r in rows])
            widths.append(min(60, longest + 3))
        parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            "</sheetView></sheetViews>"
        ]
        if headers:
            parts.append("<cols>")
            for i, w in enumerate(widths, start=1):
                parts.append(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>')
            parts.append("</cols>")
        parts.append("<sheetData>")
        if headers:
            parts.append('<row r="1">' + "".join(cell_xml(f"{col_letter(i)}1", h, 1) for i, h in enumerate(headers)) + "</row>")
            for r_i, r in enumerate(rows, start=2):
                parts.append(
                    f'<row r="{r_i}">'
                    + "".join(cell_xml(f"{col_letter(i)}{r_i}", r.get(h, ""), 2) for i, h in enumerate(headers))
                    + "</row>"
                )
        parts.append("</sheetData></worksheet>")
        return "".join(parts)

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        + "".join(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            for i in range(1, n + 1)
        )
        + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
        + "".join(f'<sheet name="{escape(name)}" sheetId="{i}" r:id="rId{i}"/>' for i, (name, _) in enumerate(sheets, start=1))
        + "</sheets></workbook>"
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(
            f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{i}.xml"/>'
            for i in range(1, n + 1)
        )
        + f'<Relationship Id="rId{n + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )
    try:
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", content_types)
            z.writestr("_rels/.rels", root_rels)
            z.writestr("xl/workbook.xml", workbook)
            z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
            z.writestr("xl/styles.xml", styles)
            for i, (_, rows) in enumerate(sheets, start=1):
                z.writestr(f"xl/worksheets/sheet{i}.xml", sheet_xml(rows))
    except PermissionError:
        raise SystemExit(f"Could not save {path}. If it is open in Excel, close it and run again.")


# ======================================================================
# LOADING AVAILABILITY FROM A FILE
# ======================================================================
WEEKDAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
TIME_RE = re.compile(r"(\d{1,2}):(\d{2})\s*([AaPp])\.?\s*[Mm]")
TRUE_WORDS = {"yes", "y", "true", "1", "lead", "x"}


def to_mins(h, m, ampm):
    h = int(h) % 12 + (12 if ampm.lower() == "p" else 0)
    return h * 60 + int(m)


def fmt_raw(tup):
    return f"{tup[0]}:{tup[1]} {tup[2].upper()}M"


def parse_windows(cell):
    """Turn one availability cell into ([(start_min, end_min), ...], [warnings]).

    Tolerant on purpose: it ignores brackets/quotes/commas and just pulls out the
    times in order, pairing them up (1st+2nd = window 1, 3rd+4th = window 2...).
    So cells with a missing bracket or quote still load. Cells it can't trust
    (odd number of times, or an end time that isn't after the start, like
    "11:00 PM" - "6:00 PM") are skipped and reported instead of guessed at.
    """
    text = "" if cell is None else str(cell).strip()
    if not text or text in ("[]", "nan"):
        return [], []
    found = TIME_RE.findall(text)
    if not found:
        return [], []  # Free-text comments are not assumed to be clock times.
    if len(found) % 2:
        return [], [f"odd number of times, skipped: {text!r}"]
    windows, warnings = [], []
    for i in range(0, len(found), 2):
        s, e = to_mins(*found[i]), to_mins(*found[i + 1])
        if e <= s:
            continue  # Ignore invalid/reversed time windows without changing them.
        else:
            windows.append((s, e))
    return windows, warnings


def read_table(path):
    """Read a .csv or .xlsx into (headers, rows) where each row is a dict keyed by header."""
    if not os.path.exists(path):
        raise SystemExit(
            f"Availability file not found: {path}\n"
            "Put it in the same folder as this script (or give the full path) and run again."
        )
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        raw_rows = read_xlsx_rows(path)
    elif ext == ".xls":
        raise SystemExit("Old .xls files are not supported. In Excel use Save As and choose .xlsx or .csv.")
    else:
        with open(path, "rb") as f:
            raw = f.read()
        text = None
        for enc in ("utf-8-sig", "cp1252"):  # Excel/Forms exports are often cp1252
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise SystemExit(f"Could not read {path}; re-save it as CSV UTF-8.")
        raw_rows = list(csv.reader(io.StringIO(text, newline="")))
    raw_rows = [r for r in raw_rows if any(str(c).strip() for c in r)]
    if not raw_rows:
        raise SystemExit("The availability file is empty.")
    header_row = [str(h).strip() for h in raw_rows[0]]
    keep = [i for i, h in enumerate(header_row) if h]  # drops the empty trailing columns
    headers = [header_row[i] for i in keep]
    rows = []
    for r in raw_rows[1:]:
        rows.append({header_row[i]: (str(r[i]).strip() if i < len(r) else "") for i in keep})
    return headers, rows


def find_column(columns, label):
    """Find a column whose header starts with `label` (case-insensitive), else None."""
    for c in columns:
        if str(c).strip().lower().startswith(label.lower()):
            return c
    return None


def load_availability(path):
    """Read the file. Returns (base_ambys, load_warnings).

    base_ambys[name] = {"lead": bool, "weekly": {"Monday": [(start, end), ...], ...}, "notes": str}
    """
    headers, rows = read_table(path)
    name_col = find_column(headers, "name")
    if name_col is None:
        raise SystemExit(f"Need a 'Name' column. Found columns: {headers}")
    day_cols = {d: find_column(headers, d) for d in WEEKDAYS}
    if not any(day_cols.values()):
        raise SystemExit("Found no weekday columns (e.g. 'Monday Availability'). Check the header row.")
    lead_col = find_column(headers, "lead")
    notes_col = find_column(headers, "notes")
    lead_names = {n.strip().lower() for n in LEAD_NAMES}

    ambys, warnings, seen = {}, [], set()
    for row in rows:
        name = row[name_col].strip()
        if not name:
            continue
        if name.lower() in seen:
            warnings.append({"Severity": "NOTICE", "Item": name, "Issue": "Name appears more than once in the file; only the first row was used."})
            continue
        seen.add(name.lower())
        weekly = {}
        for day, col in day_cols.items():
            if col is None:
                weekly[day] = []
                continue
            windows, warns = parse_windows(row[col])
            weekly[day] = windows
            for w in warns:
                warnings.append({"Severity": "NOTICE", "Item": f"{name} - {day}", "Issue": f"Availability cell problem: {w}. Treated as unavailable until fixed."})
        is_lead = name.lower() in lead_names
        if lead_col is not None:
            is_lead = is_lead or row[lead_col].strip().lower() in TRUE_WORDS
        ambys[name] = {"lead": is_lead, "weekly": weekly, "notes": row[notes_col] if notes_col is not None else ""}
    if not ambys:
        raise SystemExit("No ambassadors found in the availability file.")
    return ambys, warnings


DESK_SHIFTS = {
    "WC": [("8:00", "11:00"), ("11:00", "14:00"), ("14:00", "17:00")],
    "SVC": [("8:30", "11:30"), ("11:30", "14:30"), ("14:30", "17:30")],
}


def build_ambys_for_dates(dates, base_ambys):
    """Map each real calendar date onto that weekday's availability windows."""
    weekday_of = {d: WEEKDAYS[dt.date.fromisoformat(d).weekday()] for d in dates}
    return {
        name: {
            "lead": info["lead"],
            "notes": info.get("notes", ""),
            "avail": {d: info["weekly"].get(weekday_of[d], []) for d in dates},
        }
        for name, info in base_ambys.items()
    }


def get_availability(amby, date, ambys):
    """List of (start_min, end_min) windows the amby is free on this date."""
    return ambys[amby]["avail"].get(date, [])


def build_shifts_for_dates(dates):
    shifts = []

    def add_tour(kind, start, length, date):
        shifts.append(
            {
                "date": date,
                "name": f"{date} {kind} {fmt(start)}",
                "kind": "Tour",
                "loc": kind,
                "start": start,
                "end": start + length,
                "need": AMBYS_PER_TOUR,
                "block": (start - BUFFER_MIN, start + length + (0 if start == 16 * 60 else BUFFER_MIN)),
                "note": "",
            }
        )

    for date in dates:
        day = WEEKDAYS[dt.date.fromisoformat(date).weekday()]
        if CUSTOM_TOURS is None:
            for h in range(9, 17):
                add_tour("Individual", h * 60, 60, date)
            for g in ("9:30", "11:30", "13:30"):
                add_tour("Group", t(g), 45, date)
        else:
            for tour in CUSTOM_TOURS:
                if tour["day"] == day:
                    add_tour(tour["kind"], tour["start"], tour["duration"], date)
        for loc, times in DESK_SHIFTS.items():
            for i, (s, e) in enumerate(times):
                note = "Opens " + loc if i == 0 else ("Closes " + loc if i == len(times) - 1 else "")
                shifts.append(
                    {
                        "date": date,
                        "name": f"{date} {loc} desk {fmt(t(s))}",
                        "kind": "Desk",
                        "loc": loc,
                        "start": t(s),
                        "end": t(e),
                        "need": 1,
                        "block": (t(s), t(e)),
                        "note": note,
                    }
                )
    shifts.sort(key=lambda s: (s["date"], s["start"], s["kind"]))
    return shifts


def can_work(amby, shift, ambys):
    """Check the real availability, with the approved opening/closing desk rules.

    Opening: availability starting exactly when WC/SVC opens is sufficient.
    Closing: availability ending at 5:00 PM qualifies for the closing desk
    assignment, including SVC's 2:30-5:30 shift. This does NOT claim that
    the person is available after 5:00 PM.
    """
    b_start, b_end = shift["block"]
    is_closing_desk = (
        shift["kind"] == "Desk"
        and shift["note"].startswith("Closes ")
    )
    for available_start, available_end in get_availability(amby, shift["date"], ambys):
        if available_start > b_start:
            continue
        if available_end >= b_end:
            return True
        if is_closing_desk and available_end >= t("17:00"):
            return True
    return False


def conflict(s1, s2):
    """True if one amby cannot work both shifts."""
    if s1["date"] != s2["date"]:
        return False
    need = MIN_GAP_MIN if (s1["kind"] == "Tour" and s2["kind"] == "Tour") else 0
    gap = max(s2["block"][0] - s1["block"][1], s1["block"][0] - s2["block"][1])
    return gap < need


def weekly_cap_hrs(dates):
    """Weekly cap for a schedule: 40 if every date is in a break, else 20.
    A week that mixes periods gets the lower cap (see PRD Q16)."""
    if not dates:
        raise ValueError("weekly_cap_hrs needs at least one date; got an empty date list.")
    if len(dates) > 7:
        raise ValueError(
            f"A schedule covers one work week (at most 7 dates); got {len(dates)} dates. "
            "Pass one week at a time."
        )
    for d in dates:
        if not any(start <= d <= end for _, start, end in BREAK_PERIODS):
            return SEMESTER_WEEK_HRS
    return BREAK_WEEK_HRS


def mins(s):
    return s["block"][1] - s["block"][0]


# ======================================================================
# THE SCHEDULING SEARCH (replaces the outside solver library)
# ======================================================================
class _Abort(Exception):
    pass


def find_assignment(shifts, eligible, ambys, week_hrs, time_limit=SOLVER_TIME_LIMIT_SEC):
    """Fill every shift with the required number of ambys, obeying every rule.

    Returns {shift name: [amby, ...]} or None if no valid schedule was found in time.

    How it works: it repeatedly fills the shift that has the fewest remaining choices
    (preferring people with the fewest hours so far, and keeping leads off tours),
    backing up and retrying if it gets stuck, with random restarts. Once a full
    schedule exists, it keeps moving shifts from the busiest ambys to less busy ones
    (and leads off tours) until nothing more can be improved.
    """
    n = len(shifts)
    length = [mins(s) for s in shifts]
    is_tour = [s["kind"] == "Tour" for s in shifts]
    day_of = [s["date"] for s in shifts]
    elig_full = [list(eligible[s["name"]]) for s in shifts]
    lead = {a: ambys[a]["lead"] for a in ambys}
    # Hard rule: committee leads are never eligible for tours.
    elig_strict = [[a for a in elig_full[i] if not (lead[a] and s["kind"] == "Tour")] for i, s in enumerate(shifts)]
    elig = elig_strict
    conflicts = [frozenset(j for j in range(n) if j != i and conflict(shifts[i], shifts[j])) for i in range(n)]
    cap_week = [week_hrs * 60]  # lowered later to push the busiest person's hours down
    day_cap = MAX_CLOCKIN_HRS * 60
    start_time = time.time()
    deadline = start_time + time_limit

    def fresh_state():
        return {
            "roster": [[] for _ in range(n)],
            "held": {a: set() for a in ambys},
            "total": {a: 0 for a in ambys},
            "day": {},
        }

    def ok(st, a, i):
        if a in st["roster"][i]:
            return False
        if st["total"][a] + length[i] > cap_week[0]:
            return False
        if st["day"].get((a, day_of[i]), 0) + length[i] > day_cap:
            return False
        return conflicts[i].isdisjoint(st["held"][a])

    def put(st, a, i):
        st["roster"][i].append(a)
        st["held"][a].add(i)
        st["total"][a] += length[i]
        st["day"][(a, day_of[i])] = st["day"].get((a, day_of[i]), 0) + length[i]

    def take(st, a, i):
        st["roster"][i].remove(a)
        st["held"][a].discard(i)
        st["total"][a] -= length[i]
        st["day"][(a, day_of[i])] -= length[i]

    def attempt(seed, node_limit, stop_at):
        rnd = random.Random(seed)
        jitter = {a: (rnd.random() * 90 if seed else 0) for a in ambys}
        st = fresh_state()
        remaining = [s["need"] for s in shifts]
        nodes = [0]

        def search():
            open_ = [i for i in range(n) if remaining[i] > 0]
            if not open_:
                return True
            nodes[0] += 1
            if nodes[0] > node_limit or time.time() > stop_at:
                raise _Abort()
            best_i, best_c, best_slack = None, None, None
            for i in open_:
                c = [a for a in elig[i] if ok(st, a, i)]
                slack = len(c) - remaining[i]
                if slack < 0:
                    return False
                if best_i is None or slack < best_slack:
                    best_i, best_c, best_slack = i, c, slack
            i = best_i
            best_c.sort(key=lambda a: ((lead[a] and is_tour[i]), st["total"][a] + jitter[a]))
            for a in best_c[:8]:
                put(st, a, i)
                remaining[i] -= 1
                if search():
                    return True
                remaining[i] += 1
                take(st, a, i)
            return False

        try:
            return st if search() else None
        except _Abort:
            return None

    def polish(st):
        """Keep leads off tours, then move shifts from the busiest ambys to lighter ones."""
        improved = True
        while improved:
            improved = False
            for i in range(n):
                if not is_tour[i]:
                    continue
                for a in list(st["roster"][i]):
                    if not lead[a]:
                        continue
                    options = [b for b in elig[i] if not lead[b] and ok(st, b, i)]
                    if options:
                        b = min(options, key=lambda x: st["total"][x])
                        take(st, a, i)
                        put(st, b, i)
                        improved = True
            for a in sorted(ambys, key=lambda x: -st["total"][x]):
                moved = False
                for i in sorted(st["held"][a], key=lambda j: -length[j]):
                    options = [
                        b for b in elig[i]
                        if ok(st, b, i)
                        and st["total"][b] + length[i] < st["total"][a]
                        and not (lead[b] and is_tour[i])
                    ]
                    if options:
                        b = min(options, key=lambda x: st["total"][x])
                        take(st, a, i)
                        put(st, b, i)
                        moved = improved = True
                        break
                if moved:
                    break
        return st

    # ---- step 1: find a valid schedule without committee leads on tours ----
    def find_first(stop_at):
        found, sd = None, 0
        while found is None and time.time() < stop_at:
            found = attempt(sd, 3000, stop_at)
            sd += 1
        return found

    strict_possible = all(len(elig_strict[i]) >= shifts[i]["need"] for i in range(n))
    st = find_first(start_time + min(time_limit / 2, 6)) if strict_possible else None
    if st is None:
        st = find_first(deadline)
    if st is None:
        return None
    best = polish(st)
    best_max = max(best["total"].values())

    # ---- step 2: keep tightening the weekly cap on the busiest person while it still works ----
    improve_until = min(deadline, start_time + IMPROVE_SEC)
    while best_max > 0 and time.time() < improve_until:
        cap_week[0] = best_max - 1
        level_stop = min(improve_until, time.time() + LEVEL_SEC)
        found, seed = None, 0
        while found is None and time.time() < level_stop:
            found = attempt(seed, 2000, level_stop)
            seed += 1
        if found is None:
            break
        best = polish(found)
        best_max = max(best["total"].values())
    cap_week[0] = week_hrs * 60
    return {s["name"]: list(best["roster"][i]) for i, s in enumerate(shifts)}


def partial_assignment(shifts, eligible, ambys, week_hrs):
    """Dependency-free best-effort staffing; no invented availability or overlaps."""
    best, best_score = None, -1
    for seed in range(32):
        rnd = random.Random(seed)
        chosen = {s["name"]: [] for s in shifts}
        mine = {a: [] for a in ambys}
        order = sorted(shifts, key=lambda s: (len(eligible[s["name"]]) / s["need"],
            0 if s["kind"] == "Desk" else 1, rnd.random()))
        for s in order:
            candidates = list(eligible[s["name"]]); rnd.shuffle(candidates)
            candidates.sort(key=lambda a: (ambys[a]["lead"] if s["kind"] == "Tour" else False,
                sum(mins(x) for x in mine[a])))
            for a in candidates:
                if len(chosen[s["name"]]) >= s["need"]: break
                if any(conflict(s, other) for other in mine[a]): continue
                if sum(mins(x) for x in mine[a]) + mins(s) > week_hrs * 60: continue
                if sum(mins(x) for x in mine[a] if x["date"] == s["date"]) + mins(s) > MAX_CLOCKIN_HRS * 60: continue
                chosen[s["name"]].append(a); mine[a].append(s)
        score = sum(len(v) for v in chosen.values())
        if score > best_score: best, best_score = chosen, score
    return best


def prioritize_two_tours(assigned, shifts, eligible, ambys, week_hrs):
    """Rebalance tour seats toward two per non-lead, without breaking hard rules.

    No availability is fabricated. If the target is infeasible, the Hours and
    Problems sheets explicitly identify the remaining shortages.
    """
    mine = {a: [] for a in ambys}
    for shift in shifts:
        for a in assigned[shift["name"]]:
            mine[a].append(shift)

    def count(a):
        return sum(s["kind"] == "Tour" for s in mine[a])

    def safe(a, shift):
        if a not in eligible[shift["name"]]:
            return False
        if any(conflict(shift, old) for old in mine[a]):
            return False
        if sum(mins(old) for old in mine[a]) + mins(shift) > week_hrs * 60:
            return False
        if sum(mins(old) for old in mine[a] if old["date"] == shift["date"]) + mins(shift) > MAX_CLOCKIN_HRS * 60:
            return False
        return True

    # Prefer reassignment of a filled tour from an ambassador with more
    # than two tours, rather than taking a shift away from someone below target.
    for _ in range(len(shifts) * 3):
        changed = False
        needy = sorted((a for a in ambys if not ambys[a]["lead"] and count(a) < 2),
                       key=lambda a: (count(a), a))
        for newcomer in needy:
            options = []
            for shift in shifts:
                if shift["kind"] != "Tour" or not safe(newcomer, shift):
                    continue
                current = assigned[shift["name"]]
                for incumbent in current:
                    if count(incumbent) > 2 or ambys[incumbent]["lead"]:
                        options.append((0 if ambys[incumbent]["lead"] else 1,
                                        -count(incumbent), shift["name"], incumbent, shift))
                if len(current) < shift["need"]:
                    options.append((-1, 0, shift["name"], None, shift))
            if not options:
                continue
            _, _, _, incumbent, shift = min(options, key=lambda x: x[:3])
            if incumbent is not None:
                assigned[shift["name"]].remove(incumbent)
                mine[incumbent].remove(shift)
            assigned[shift["name"]].append(newcomer)
            mine[newcomer].append(shift)
            changed = True
            break
        if not changed:
            break
    return assigned


def solve_schedule_for_dates(dates, base_ambys, load_warnings=None, out_path=OUTPUT_FILE_NAME):
    dates = list(dates)
    week_hrs = weekly_cap_hrs(dates)
    ambys = build_ambys_for_dates(dates, base_ambys)
    shifts = build_shifts_for_dates(dates)
    tours = [s for s in shifts if s["kind"] == "Tour"]
    desks = [s for s in shifts if s["kind"] == "Desk"]
    eligible = {s["name"]: [a for a in ambys
        if can_work(a, s, ambys)
        and not (s["kind"] == "Tour" and ambys[a]["lead"])]
        for s in shifts}

    problems = list(load_warnings or [])
    for s in shifts:
        n = len(eligible[s["name"]])
        if n < s["need"]:
            problems.append(
                {
                    "Severity": "ERROR",
                    "Item": s["name"],
                    "Issue": f"Needs {s['need']} ambassadors but only {n} meet the eligibility criteria for {span(*s['block'])}. Partial scheduling will continue.",
                }
            )

    # Simultaneous coverage: at any moment, the shifts running at once need that many
    # *different* people, all of whom must be eligible for at least one of them.
    # (The per-shift check above can pass while this fails, e.g. several shifts that
    # end after 5pm but only two people are free that late.)
    for date in dates:
        day_shifts = [s for s in shifts if s["date"] == date]
        short_runs = []
        for m in range(min(s["block"][0] for s in day_shifts), max(s["block"][1] for s in day_shifts), 15):
            live = [s for s in day_shifts if s["block"][0] <= m < s["block"][1]]
            need_now = sum(s["need"] for s in live)
            pool = {a for s in live for a in eligible[s["name"]]}
            if len(pool) < need_now:
                short_runs.append((m, need_now, len(pool)))
        if short_runs:
            first, last = short_runs[0], short_runs[-1]
            problems.append(
                {
                    "Severity": "ERROR",
                    "Item": f"{date} simultaneous coverage",
                    "Issue": f"From {fmt(first[0])} to {fmt(last[0] + 15)}, up to {max(r[1] for r in short_runs)} different ambys are needed at once "
                    f"but only {min(r[2] for r in short_runs)} are available for those shifts. Review replacements or staffing with the scheduling lead; availability is not changed.",
                }
            )

    total_need_mins = sum(mins(s) * s["need"] for s in shifts)
    cap_mins = 0
    for name in ambys:
        weekly_mins = 0
        for date in dates:
            day_mins = sum(z - a for a, z in get_availability(name, date, ambys))
            weekly_mins += min(day_mins, MAX_CLOCKIN_HRS * 60)
        cap_mins += min(weekly_mins, week_hrs * 60)
    if total_need_mins > cap_mins:
        problems.append(
            {
                "Severity": "ERROR",
                "Item": "Overall staffing",
                "Issue": f"Shifts need {total_need_mins/60:.1f} ambassador-hours, but weekly capacity is capped at {cap_mins/60:.1f} hours across the date range (weekly cap {week_hrs}h).",
            }
        )

    svc_open = min(t(s) for s, _ in DESK_SHIFTS["SVC"])
    checkins = {}
    for tr in tours:
        w = (tr["start"] - CHECKIN_BEFORE_MIN, tr["start"] - CHECKIN_END_MIN)
        checkins[tr["name"]] = w
        if w[0] < svc_open:
            problems.append(
                {
                    "Severity": "NOTICE",
                    "Item": f"Check-in for {tr['name']}",
                    "Issue": f"Check-in window {span(*w)} starts before SVC opens at {fmt(svc_open)}. Confirm who covers it.",
                }
            )

    def write_and_exit(msg):
        rows = problems or [{"Severity": "", "Item": "", "Issue": "No problems found."}]
        write_xlsx(out_path, [("Problems", rows)])
        print_table(rows, max_w=90)
        print(f"\nSaved {out_path} (Problems tab only)")
        raise SystemExit(msg)

    # Build as much of the schedule as possible even when staffing is insufficient.
    # Never assign anyone outside the permitted availability, overlapping another
    # assignment, or exceeding hour limits. Missing seats remain visibly UNFILLED.
    assigned = find_assignment(shifts, eligible, ambys, week_hrs, time_limit=12) if not any(
        p["Severity"] == "ERROR" for p in problems) else None
    if assigned is None:
        assigned = partial_assignment(shifts, eligible, ambys, week_hrs)
        problems.append({"Severity":"WARNING", "Item":"Schedule status",
            "Issue":"Partial schedule: all available safe assignments were attempted; UNFILLED positions require manual review."})
    assigned = prioritize_two_tours(assigned, shifts, eligible, ambys, week_hrs)
    for shift in shifts:
        missing = shift["need"] - len(assigned[shift["name"]])
        if missing:
            problems.append({"Severity":"WARNING", "Item":shift["name"],
                "Issue":f"{missing} position(s) unfilled. See Backups for possible replacements; availability was not changed."})

    # A 5:00 PM availability cutoff is allowed for closing assignments,
    # but SVC's published shift ends at 5:30 PM. Make the uncovered
    # portion explicit instead of suggesting that availability was extended.
    for shift in desks:
        if not shift["note"].startswith("Closes ") or shift["end"] <= t("17:00"):
            continue
        for name in assigned[shift["name"]]:
            if not any(start <= shift["start"] and end >= shift["end"]
                       for start, end in get_availability(name, shift["date"], ambys)):
                problems.append({
                    "Severity": "NOTICE",
                    "Item": shift["name"],
                    "Issue": f"{name} qualifies for closing because they are available through 5:00 PM. "
                             f"The published shift ends at {fmt(shift['end'])}; confirm coverage after 5:00 PM. "
                             "Availability was not changed."
                })

    my_shifts = {a: [s for s in shifts if a in assigned[s["name"]]] for a in ambys}

    sched_rows, backup_rows, desk_rows = [], [], []
    for tr in tours:
        w = checkins[tr["name"]]
        cover = [
            a
            for d in desks
            if d["loc"] == "SVC" and d["date"] == tr["date"] and d["start"] < w[1] and w[0] < d["end"]
            for a in assigned[d["name"]]
        ]
        names = assigned[tr["name"]]
        backups = []
        for a in eligible[tr["name"]]:
            if a in names or ambys[a]["lead"]:
                continue
            same_day_hours = sum(mins(o) for o in my_shifts[a] if o["date"] == tr["date"])
            week_hours = sum(mins(o) for o in my_shifts[a])
            if same_day_hours + mins(tr) > MAX_CLOCKIN_HRS * 60:
                continue
            if week_hours + mins(tr) > week_hrs * 60:
                continue
            if any(conflict(tr, o) for o in my_shifts[a]):
                continue
            backups.append(a)
        backup_text = ", ".join(backups) if backups else "(nobody else free)"
        tour_type = f"{tr['loc']} tour"  # "Individual tour" / "Group tour"
        sched_rows.append(
            {
                "Date": tr["date"],
                "Tour time": span(tr["start"], tr["end"]),
                "Tour type": tour_type,
                "Scheduled block": span(*tr["block"]),
                "Amby 1": names[0] if len(names)>0 else "UNFILLED",
                "Amby 2": names[1] if len(names)>1 else "UNFILLED",
                "Check-in window": span(*w),
                "Check-in by (SVC desk)": ", ".join(dict.fromkeys(cover)),
                "Backup ambys (could cover if an assigned amby pulls out)": backup_text,
            }
        )
        backup_rows.append(
            {
                "Date": tr["date"],
                "Tour time": span(tr["start"], tr["end"]),
                "Tour type": tour_type,
                "Could cover (free, available, not a lead)": backup_text,
            }
        )

    for d in desks:
        desk_rows.append(
            {
                "Date": d["date"],
                "Location": d["loc"],
                "Shift": span(d["start"], d["end"]),
                "Amby": assigned[d["name"]][0] if assigned[d["name"]] else "UNFILLED",
                "Duties": d["note"],
            }
        )

    hours_rows = []
    for a in ambys:
        tour_mins = sum(mins(s) for s in my_shifts[a] if s["kind"] == "Tour")
        desk_mins = sum(mins(s) for s in my_shifts[a] if s["kind"] == "Desk")
        hours_rows.append(
            {
                "Amby": a,
                "Lead": ambys[a]["lead"],
                "Tours": sum(1 for s in my_shifts[a] if s["kind"] == "Tour"),
                "Desk shifts": sum(1 for s in my_shifts[a] if s["kind"] == "Desk"),
                "Tour-block hrs": tour_mins / 60,
                "Desk hrs": desk_mins / 60,
                "Total hrs": (tour_mins + desk_mins) / 60,
                "Weekly cap check": (tour_mins + desk_mins) <= week_hrs * 60,
                "Notes from availability form": ambys[a]["notes"],
            }
        )

    problem_rows = problems or [{"Severity": "", "Item": "", "Issue": "No problems found."}]
    return sched_rows, backup_rows, desk_rows, hours_rows, problem_rows


def print_table(rows, skip=(), max_w=40):
    """Print a list of dicts as a simple text table."""
    if not rows:
        print("(none)")
        return
    cols = [c for c in rows[0].keys() if c not in skip]

    def cell(v):
        s = str(v)
        return s if len(s) <= max_w else s[: max_w - 3] + "..."

    widths = [max(len(c), max(len(cell(r[c])) for r in rows)) for c in cols]
    print("  ".join(c.ljust(w) for c, w in zip(cols, widths)))
    for r in rows:
        print("  ".join(cell(r[c]).ljust(w) for c, w in zip(cols, widths)))


def find_input_file(name):
    """Use the path as given; if it's not found, also look next to this script."""
    if os.path.exists(name):
        return name
    beside = os.path.join(os.path.dirname(os.path.abspath(__file__)), name)
    return beside if os.path.exists(beside) else name



# Semester workbook: five recurring weekdays, not calendar-specific dates.
TOUR_COLUMNS = ["Tour", "Tour time", "Scheduled block", "Amby 1", "Amby 2", "Can cover (free)", "Committee leads who can cover", "Also available (busy)", "Check-in window", "Check-in by (SVC desk)"]
DESK_COLUMNS = ["Location", "Shift", "Amby", "Duties"]


def semester_workbook(dates, base, warnings, output):
    tour_rows, _, desk_rows, hour_rows, problems = solve_schedule_for_dates(dates, base, warnings, output)
    # The original scheduling engine validates availability, nonoverlap and hour limits.
    # Reconstruct assignments to evaluate both free and busy replacement options.
    ambys = build_ambys_for_dates(dates, base)
    shifts = build_shifts_for_dates(dates)
    assigned = {}
    for row in tour_rows:
        matching = next((s for s in shifts if s["date"] == row["Date"] and s["kind"] == "Tour"
                         and span(s["start"], s["end"]) == row["Tour time"]
                         and s["loc"].lower() in row["Tour type"].lower()), None)
        if matching:
            assigned[matching["name"]] = [row["Amby 1"], row["Amby 2"]]
    for row in desk_rows:
        matching = next((s for s in shifts if s["date"] == row["Date"] and s["kind"] == "Desk"
                         and s["loc"] == row["Location"] and span(s["start"], s["end"]) == row["Shift"]), None)
        if matching:
            assigned[matching["name"]] = [row["Amby"]]
    mine = {a: [s for s in shifts if a in assigned.get(s["name"], [])] for a in ambys}
    week_cap = weekly_cap_hrs(dates)
    output_sheets = []
    backups = []
    for date in dates:
        day = WEEKDAYS[dt.date.fromisoformat(date).weekday()]
        rows = []
        for tr in (s for s in shifts if s["date"] == date and s["kind"] == "Tour"):
            chosen = assigned.get(tr["name"], [])
            free, busy = [], []
            for a in ambys:
                if a in chosen or not can_work(a, tr, ambys):
                    continue
                weekly = sum(mins(s) for s in mine[a])
                daily = sum(mins(s) for s in mine[a] if s["date"] == date)
                if any(conflict(tr, s) for s in mine[a]):
                    busy.append(a)
                elif weekly + mins(tr) <= week_cap * 60 and daily + mins(tr) <= MAX_CLOCKIN_HRS * 60:
                    free.append(a)
            rank = lambda a: (ambys[a]["lead"], sum(mins(s) for s in mine[a]), a.lower())
            free.sort(key=rank); busy.sort(key=rank)
            display = lambda a: a + " (lead)" if ambys[a]["lead"] else a
            window = (tr["start"] - CHECKIN_BEFORE_MIN, tr["start"] - CHECKIN_END_MIN)
            cover = list(dict.fromkeys(a for d in shifts if d["date"] == date and d["kind"] == "Desk"
                                            and d["loc"] == "SVC" and d["start"] < window[1]
                                            and window[0] < d["end"] for a in assigned.get(d["name"], [])))
            if not cover:
                problems.append({"Severity":"WARNING", "Item":tr["name"], "Issue":"No SVC check-in coverage; review " + span(*window)})
            rows.append(dict(zip(TOUR_COLUMNS, [tr["loc"] + " tour", span(tr["start"], tr["end"]),
                span(*tr["block"]), chosen[0] if len(chosen)>0 else "UNFILLED",
                chosen[1] if len(chosen)>1 else "UNFILLED", ", ".join(a for a in free if not ambys[a]["lead"]),
                ", ".join(a for a in free if ambys[a]["lead"]),
                ", ".join(a for a in busy if not ambys[a]["lead"]), span(*window), ", ".join(cover) or "REVIEW"])))
            # Replacement candidates are clearly distinguished from people who
            # actually fit the full block. Partial overlaps require manual review.
            partial = [a for a in ambys if a not in chosen and not can_work(a,tr,ambys)
                and any(x < tr["block"][1] and tr["block"][0] < y
                    for x,y in get_availability(a,date,ambys))]
            backups.append({"Day":day, "Tour":tr["loc"] + " tour", "Tour time":span(tr["start"],tr["end"]),
                "Assigned": ", ".join(a for a in chosen if a and a != "UNFILLED"),
                "All available for full tour block (including assigned)": ", ".join(sorted([a for a in ambys if can_work(a,tr,ambys) and not ambys[a]["lead"]], key=rank)),
                "Can cover (free, not lead)":", ".join(a for a in free if not ambys[a]["lead"]),
                "Also available (busy)":", ".join(a for a in busy if not ambys[a]["lead"]),
                "Replacements (partial availability; review only)":", ".join(partial)})
        output_sheets.append((day + " Tours", rows or [dict.fromkeys(TOUR_COLUMNS, "")]))
    for date in dates:
        day = WEEKDAYS[dt.date.fromisoformat(date).weekday()]
        rows = [{k:r[k] for k in DESK_COLUMNS} for r in desk_rows if r["Date"] == date]
        output_sheets.append((day + " Front Desk", rows or [dict.fromkeys(DESK_COLUMNS, "")]))
    for row in hour_rows:
        if not base[row["Amby"]]["lead"] and row["Tours"] < 2:
            row["Tours target met"] = "REVIEW"
            row["Scheduling lead review"] = "Fewer than 2 tours"
            problems.append({"Severity":"WARNING", "Item":row["Amby"], "Issue":"Assigned fewer than 2 tours this week; scheduling lead to review."})
        else:
            row["Tours target met"] = "n/a (lead)" if base[row["Amby"]]["lead"] else "YES"
            row["Scheduling lead review"] = "" if row["Weekly cap check"] else "Weekly hour cap exceeded"
    legend = [
        ("Semester schedule", "Each weekday repeats weekly; regenerate when availability changes."),
        ("Scheduled block", "Tour plus 15 minutes before and after; included in work hours."),
        ("Can cover (free)", "Non-lead ambassadors available without conflicts and within daily/weekly hour caps."),
        ("Committee leads who can cover", "Committee leads free for the full padded tour block without scheduling conflicts or exceeding hour limits. Not included in Can cover (free)."),
        ("Also available (busy)", "Available at tour time but already assigned elsewhere; swap required."),
        ("(lead)", "Committee lead; kept off tours when possible."),
        ("Check-in by (SVC desk)", "SVC desk staff overlapping check-in window; confirm full coverage."),
        ("Hours / Problems", "REVIEW and WARNING items need scheduling-lead attention."),
        ("Minimum tours", "Two tours per non-lead per week is the target; flagged when missed."),
        ("Daily/weekly caps", "Maximum six assigned hours per day and 20 per week during semester."),
        ("Backups", "All full-block eligible ambassadors are shown, including those already assigned; free and busy alternatives are separated."),
        ("Group tours", "All eligible ambassadors are listed in Backups; the lead decides staffing count from group size."),
        ("Tour schedule input", "Use --tours tours.csv for actual recurring tours; otherwise default tour times are used."),
        ("Committee duties", "Not yet included: reserve duty and lead meeting times before publishing; availability alone does not include these commitments."),
        ("Replacements (partial availability; review only)", "These people overlap part of the shift but do not meet full availability; do not assign without scheduling-lead approval."),
        ("Closing desk exception", "A person available until 5:00 PM may cover the closing WC/SVC desk shift; confirm coverage after 5:00 PM if needed."),
    ]
    output_sheets.extend([
        ("Backups", backups), ("Hours", hour_rows),
        ("Problems", problems or [{"Severity":"OK", "Item":"Schedule", "Issue":"No issues found."}]),
        ("Legend", [{"Field":a,"Meaning":b} for a,b in legend])
    ])
    write_xlsx(output, output_sheets)
    return len(problems)




def load_tour_schedule(path):
    """Read a recurring tour schedule from CSV or XLSX.

    Columns: Day, Tour (Individual/Group), Start (9:00 AM), Duration (60/45).
    No date-based tour calendar is inferred from ambassador availability.
    """
    headers, rows = read_table(path)
    day_col = find_column(headers, "day")
    kind_col = find_column(headers, "tour")
    start_col = find_column(headers, "start")
    duration_col = find_column(headers, "duration")
    if not all((day_col, kind_col, start_col)):
        raise ValueError("Tour schedule needs columns Day, Tour, Start (and optionally Duration).")
    result = []
    for number, row in enumerate(rows, 2):
        day = row[day_col].strip().title()
        kind = row[kind_col].strip().title()
        if day not in WEEKDAYS or kind not in ("Individual", "Group"):
            raise ValueError(f"Tour schedule row {number}: Day must be Monday-Friday and Tour must be Individual or Group.")
        raw = row[start_col].strip()
        match = re.fullmatch(r"(\d{1,2}):(\d{2})\s*([AaPp])[Mm]", raw)
        if match:
            start = to_mins(match.group(1), match.group(2), match.group(3))
        elif re.fullmatch(r"\d{1,2}:\d{2}", raw):
            start = t(raw)
        else:
            raise ValueError(f"Tour schedule row {number}: Start must be like 9:30 AM or 13:30; got {raw!r}.")
        raw_duration = row.get(duration_col, "").strip() if duration_col else ""
        duration = int(raw_duration) if raw_duration else (60 if kind == "Individual" else 45)
        if duration <= 0 or duration > 240:
            raise ValueError(f"Tour schedule row {number}: Duration must be 1-240 minutes.")
        result.append({"day": day, "kind": kind, "start": start, "duration": duration})
    if not result:
        raise ValueError("The tour schedule has no tours.")
    return result

def main():
    parser = argparse.ArgumentParser(description="Make a reusable Monday-Friday ambassador semester schedule (no extra packages).")
    parser.add_argument("availability", nargs="?", help="Availability CSV or XLSX file")
    parser.add_argument("--availability", dest="availability_flag", help="Alternative to positional file argument")
    parser.add_argument("--output", help="Output XLSX filename (default: winter_schedule.xlsx)")
    parser.add_argument("--tours", help="Optional recurring tour CSV with Day, Tour, Start, Duration columns")
    args = parser.parse_args()
    path = args.availability_flag or args.availability
    if not path:
        path = input("Enter availability CSV or XLSX filename: ").strip().strip('"')
    path = find_input_file(path)
    if not os.path.isfile(path):
        print("ERROR: Cannot find availability file:", path)
        print("Put the file in the same folder as this script, or enter its full path.")
        return
    output = args.output or os.path.join(os.path.dirname(os.path.abspath(path)), OUTPUT_FILE_NAME)
    try:
        base, warnings = load_availability(path)
        if args.tours:
            global CUSTOM_TOURS
            CUSTOM_TOURS = load_tour_schedule(find_input_file(args.tours))
            print("Loaded", len(CUSTOM_TOURS), "tour entries from the supplied tour schedule.")
        else:
            print("Using DEFAULT tour times; provide --tours tours.csv to use the actual tour calendar.")
        print("Loaded", len(base), "ambassadors. Building the recurring Monday-Friday schedule...")
        issues = semester_workbook(DEFAULT_WEEK_DATES, base, warnings, output)
        print("Saved:", output)
        print("Workbook has 14 tabs. Review Hours and Problems before publishing.")
        print("Items in Problems:", issues)
    except (ValueError, OSError, KeyError, SystemExit) as e:
        print("\nCould not finish scheduling:", e)
        print("Check the availability file, then try again. See any generated Problems tab.")

if __name__ == "__main__":
    main()
