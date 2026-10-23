"""
Availability loader (PRD item I-03).

Reads the ambassador availability workbook (one row per ambassador, one column
per weekday, each cell holding a JSON-like list of time windows) and returns
availability for specific dates plus a list of data-quality issues.

Preview what the scheduler will see, using a real file (nothing is saved):
    python availability_loader.py "data/Fall 2026 Availability.xlsx" 2026-11-02

Use from code:
    from availability_loader import load_availability, week_dates
    result = load_availability("data/Fall 2026 Availability.xlsx", week_dates("2026-11-02"))
    result["ambys"]["Some Name"]["windows"]["2026-11-02"]   # [(start_min, end_min), ...]
    result["issues"]                                         # rows for the Problems tab

Real files contain personal information. Keep them in data/ (git-ignored). Email
addresses are never read into the result.
"""
import json
import re
import sys
from datetime import date, datetime, timedelta

from openpyxl import load_workbook

# datetime.weekday(): Monday = 0 ... Sunday = 6. The workbook has Monday to Saturday.
DAY_NAMES = {0: "monday", 1: "tuesday", 2: "wednesday", 3: "thursday", 4: "friday", 5: "saturday"}

# Peach = Office theme accent 2 (orange) at roughly 60% lighter. Committee leads are highlighted peach.
PEACH_THEME_INDEX = 5
PEACH_TINT_RANGE = (0.4, 0.8)
PEACH_RGB = {"FFF8CBAD", "FFFCE4D6", "FFF4B084"}

TIME_RE = re.compile(r"(\d{1,2}):(\d{2})\s*([AaPp])\.?[Mm]\.?")
STRICT_TIME_RE = re.compile(r"^\s*(\d{1,2}):(\d{2})\s*([AaPp])\.?[Mm]\.?\s*$")


class AvailabilityFileError(Exception):
    """The file cannot be used at all (missing columns, duplicate names, no people)."""


# ---------- small helpers ----------
def fmt_time(mins):
    h, m = divmod(mins, 60)
    return f"{(h - 1) % 12 + 1}:{m:02d}{'am' if h < 12 else 'pm'}"


def fmt_windows(windows):
    return ", ".join(f"{fmt_time(a)}-{fmt_time(b)}" for a, b in windows) or "none"


def _to_minutes(hour, minute, ampm):
    hour, minute = int(hour), int(minute)
    if not (1 <= hour <= 12 and 0 <= minute <= 59):
        raise ValueError(f"invalid time {hour}:{minute:02d}")
    hour = hour % 12 + (12 if ampm.lower() == "p" else 0)
    return hour * 60 + minute


def parse_time(text):
    """'8:00 AM' -> 480. Raises ValueError for anything else."""
    m = STRICT_TIME_RE.match(str(text))
    if not m:
        raise ValueError(f"unreadable time {text!r}")
    return _to_minutes(*m.groups())


def normalize_windows(windows):
    """Sort and merge overlapping or touching windows."""
    merged = []
    for start, end in sorted(windows):
        if merged and start <= merged[-1][1]:
            merged[-1] = (merged[-1][0], max(merged[-1][1], end))
        else:
            merged.append((start, end))
    return merged


def parse_cell(raw):
    """
    Returns (windows, status). status is one of:
      blank        empty cell
      ok           clean JSON list of [start, end] pairs ('[]' means not available)
      repaired     malformed, but time pairs could be recovered (a human should confirm)
      unparseable  could not be read; treated as not available
    """
    if raw is None or str(raw).strip() == "":
        return [], "blank"
    text = str(raw).strip()
    try:
        data = json.loads(text)
        if isinstance(data, list) and all(
            isinstance(w, list) and len(w) == 2 and all(isinstance(x, str) for x in w) for w in data
        ):
            return [(parse_time(a), parse_time(b)) for a, b in data], "ok"
    except ValueError:
        pass
    found = TIME_RE.findall(text)
    if len(found) >= 2 and len(found) % 2 == 0:
        try:
            mins = [_to_minutes(*f) for f in found]
        except ValueError:
            return [], "unparseable"
        return list(zip(mins[0::2], mins[1::2])), "repaired"
    return [], "unparseable"


def is_peach(cell):
    fill = cell.fill
    if fill is None or fill.fill_type != "solid":
        return False
    color = fill.fgColor
    if color.type == "theme":
        low, high = PEACH_TINT_RANGE
        return color.theme == PEACH_THEME_INDEX and low <= (color.tint or 0) <= high
    if color.type == "rgb":
        return str(color.rgb).upper() in PEACH_RGB
    return False


def other_fill_label(cell):
    """Name of a non-peach highlight, or None if the cell has no highlight."""
    fill = cell.fill
    if fill is None or fill.fill_type != "solid" or is_peach(cell):
        return None
    color = fill.fgColor
    if color.type == "rgb":
        rgb = str(color.rgb).upper()
        if rgb == "00000000":
            return None
        return {"FFFFFF00": "yellow", "FFFF0000": "red"}.get(rgb, f"color {rgb}")
    if color.type == "theme":
        if color.theme == PEACH_THEME_INDEX and (color.tint or 0) < 0.2:
            return "orange"
        return f"theme color {color.theme}"
    return "an unrecognized color"


def week_dates(start, days=6):
    """['2026-11-02', ..., '2026-11-07'] for a Monday-to-Saturday week starting at `start`."""
    first = start if isinstance(start, date) else datetime.strptime(start, "%Y-%m-%d").date()
    return [(first + timedelta(days=i)).isoformat() for i in range(days)]


def _clean_name(value):
    return " ".join(str(value).replace('""', '"').split())


# ---------- main entry point ----------
def load_availability(path, dates, sheet=None):
    """
    Read the workbook and return:
      {
        "ambys":  {name: {"lead": bool, "windows": {iso_date: [(start_min, end_min), ...]}, "notes": str}},
        "issues": [{"Severity": "ERROR|WARNING|NOTICE", "Item": ..., "Issue": ...}, ...],
      }
    `dates` is a list of ISO date strings (at most 7). Raises AvailabilityFileError for unusable files.
    """
    dates = list(dates)
    if not dates or len(dates) > 7:
        raise ValueError("dates must contain between 1 and 7 ISO dates (one work week at a time)")
    parsed_dates = [datetime.strptime(d, "%Y-%m-%d").date() for d in dates]

    wb = load_workbook(path)  # not read-only: fill colors are needed
    ws = wb[sheet] if sheet else wb.active

    # header row -> column positions (0-based)
    headers = {}
    for idx, cell in enumerate(ws[1]):
        if cell.value:
            headers[str(cell.value).strip().lower()] = idx
    if "name" not in headers:
        raise AvailabilityFileError("The first row needs a 'Name' column.")
    day_col = {}
    for d in parsed_dates:
        day = DAY_NAMES.get(d.weekday())
        if day is None:
            continue  # Sunday: nobody is available, nothing to read
        match = [i for h, i in headers.items() if h.startswith(day)]
        if not match:
            raise AvailabilityFileError(f"No column found for {day.title()} (expected e.g. '{day.title()} Availability').")
        day_col[d.isoformat()] = match[0]
    notes_col = next((i for h, i in headers.items() if h.startswith("notes")), None)
    name_col = headers["name"]

    ambys, issues, seen = {}, [], {}
    for row in ws.iter_rows(min_row=2):
        name_cell = row[name_col] if name_col < len(row) else None
        if name_cell is None or name_cell.value is None or not str(name_cell.value).strip():
            continue
        name = _clean_name(name_cell.value)
        if name in seen:
            raise AvailabilityFileError(f"'{name}' appears twice (rows {seen[name]} and {name_cell.row}). Names must be unique.")
        seen[name] = name_cell.row

        lead = is_peach(name_cell)
        label = other_fill_label(name_cell)
        if label:
            issues.append({"Severity": "NOTICE", "Item": name,
                           "Issue": f"Name is highlighted {label} in the file. Only peach means committee lead, "
                                    f"so this is not treated as a lead. Confirm what this color means."})

        windows_by_date = {}
        for iso in dates:
            col = day_col.get(iso)
            raw = row[col].value if (col is not None and col < len(row)) else None
            windows, status = parse_cell(raw)
            cleaned = []
            for start, end in windows:
                if end > start:
                    cleaned.append((start, end))
                else:
                    issues.append({"Severity": "WARNING", "Item": name,
                                   "Issue": f"{iso}: window {fmt_time(start)}-{fmt_time(end)} ends before it starts and was ignored."})
            windows = normalize_windows(cleaned)
            if status == "repaired":
                issues.append({"Severity": "NOTICE", "Item": name,
                               "Issue": f"{iso}: availability was badly formatted in the file (row {name_cell.row}) and was read as "
                                        f"{fmt_windows(windows)}. Please confirm."})
            elif status == "unparseable":
                issues.append({"Severity": "WARNING", "Item": name,
                               "Issue": f"{iso}: availability text could not be read (row {name_cell.row}), so it is treated as "
                                        f"not available. Fix it in the source file."})
            windows_by_date[iso] = windows

        notes = ""
        if notes_col is not None and notes_col < len(row) and row[notes_col].value:
            notes = str(row[notes_col].value).strip()
            if notes:
                issues.append({"Severity": "NOTICE", "Item": name,
                               "Issue": f"Has a note or special request in the file (row {name_cell.row}). Read it before scheduling."})
        if not any(windows_by_date.values()):
            issues.append({"Severity": "NOTICE", "Item": name, "Issue": "No availability on any of these dates."})

        ambys[name] = {"lead": lead, "windows": windows_by_date, "notes": notes}

    if not ambys:
        raise AvailabilityFileError("No ambassadors found. Check that names start in row 2.")
    return {"ambys": ambys, "issues": issues}


# ---------- command-line preview ----------
def _preview(path, start):
    dates = week_dates(start)
    result = load_availability(path, dates)
    ambys, issues = result["ambys"], result["issues"]
    leads = [n for n, a in ambys.items() if a["lead"]]
    print(f"Read {len(ambys)} ambassadors for {dates[0]} to {dates[-1]}.")
    print(f"Committee leads (peach): {len(leads)}: {', '.join(leads) or 'none'}\n")
    print("Ambassadors with any availability, by day:")
    for iso in dates:
        n = sum(1 for a in ambys.values() if a["windows"][iso])
        print(f"  {iso}: {n}")
    print(f"\nIssues found: {len(issues)}")
    for sev in ("ERROR", "WARNING", "NOTICE"):
        for row in (i for i in issues if i["Severity"] == sev):
            print(f"  [{sev}] {row['Item']}: {row['Issue']}")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        raise SystemExit('Usage: python availability_loader.py "<file.xlsx>" <YYYY-MM-DD of a Monday>')
    _preview(sys.argv[1], sys.argv[2])
