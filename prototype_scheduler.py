"""
Ambassador scheduling prototype (multi-day week with weekly caps).

Run:  python prototype_scheduler.py                       (fake roster)
      python prototype_scheduler.py --availability "data/<file>.xlsx" --start 2026-11-02
        (--start is a Monday; the dates are Monday to Saturday)
Needs: pip install ortools pandas openpyxl

What it does
  - builds all shifts for a date range: tours (2 ambys each, 15 min before/after),
    WC and SVC desk shifts (1 amby each, openers/closers noted)
  - PRE-CHECK: before solving, reports any shift with too few available ambys,
    plus total staffing capacity vs. need, plus check-in windows nobody covers
  - respects availability, no overlapping shifts, min gap between tours,
    6-hour daily clock-in cap, weekly cap (20h semester, 40h break), and keeps committee leads off tours
  - requires MIN_TOURS_PER_WEEK tours for everyone who can reach it (R7); others are listed in Problems
    and marked "needs a decision" (--strict-min-tours stops the run instead)
  - check-in for each tour is handled by the SVC desk amby (listed in output)
  - writes schedule_output.xlsx: Schedule, Front Desk, Backups, Hours, Problems, Legend
"""
from __future__ import annotations

import argparse
from datetime import datetime

from ortools.sat.python import cp_model
import pandas as pd
from openpyxl.styles import Alignment

from availability_loader import AvailabilityFileError, load_availability, normalize_windows, week_dates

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
SOLVER_TIME_LIMIT_SEC = 30
MIN_TOURS_PER_WEEK = 2         # HARD rule R7 for everyone who can reach it (team answer to Q3; supervisor to confirm)
LEADS_EXEMPT_FROM_MIN_TOURS = True   # committee leads are not required to reach the minimum (PRD Q4 still open)
# Team decision (to be confirmed with the supervisor): a window ending at LATE_END_FROM runs to LATE_END_TO.
# Minutes after midnight. Turn off with --no-late-extension.
LATE_END_FROM = 17 * 60        # 5:00 PM
LATE_END_TO = 17 * 60 + 30     # 5:30 PM
DEFAULT_DAYS = 6               # Monday to Saturday
OUTPUT_FILE = "schedule_output.xlsx"
BREAK_PERIODS = [
    ("Winter break", "2026-12-12", "2027-01-10"),
    ("Summer break", "2027-05-08", "2027-08-22"),
]
DEFAULT_WEEK_DATES = ["2026-11-02", "2026-11-03", "2026-11-04"]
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


BASE_AMBYS = {
    "Ava": {"windows": [("8:00", "17:30")], "lead": False},
    "Ben": {"windows": [("8:00", "17:30")], "lead": False},
    "Chloe": {"windows": [("8:00", "14:00")], "lead": False},
    "Dev": {"windows": [("11:00", "17:30")], "lead": False},
    "Elena": {"windows": [("8:00", "17:30")], "lead": False},
    "Farid": {"windows": [("9:00", "16:00")], "lead": False},
    "Grace": {"windows": [("10:00", "17:30")], "lead": False},
    "Hugo": {"windows": [("8:00", "17:30")], "lead": False},
    "Ivy": {"windows": [("8:00", "17:30")], "lead": True},
    "Jonah": {"windows": [("8:00", "17:30")], "lead": False},
    "Kai": {"windows": [("8:00", "17:30")], "lead": False},
    "Luna": {"windows": [("8:00", "17:30")], "lead": False},
}

DESK_SHIFTS = {
    "WC": [("8:00", "11:00"), ("11:00", "14:00"), ("14:00", "17:00")],
    "SVC": [("8:30", "11:30"), ("11:30", "14:30"), ("14:30", "17:30")],
}


def build_ambys_for_dates(dates):
    """Fake roster in the same shape the loader returns:
    {name: {"lead": bool, "windows": {iso_date: [(start_min, end_min), ...]}}}."""
    return {
        name: {
            "lead": info["lead"],
            "windows": {date: [(t(a), t(b)) for a, b in info["windows"]] for date in dates},
        }
        for name, info in BASE_AMBYS.items()
    }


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
                "block": (start - BUFFER_MIN, start + length + BUFFER_MIN),
                "note": "",
            }
        )

    for date in dates:
        for h in range(9, 17):
            add_tour("Individual", h * 60, 60, date)
        for g in ("9:30", "11:30", "13:30"):
            add_tour("Group", t(g), 45, date)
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
    """True if the shift's padded block fits inside any ONE availability window that day."""
    start, end = shift["block"]
    return any(a <= start and end <= b for a, b in ambys[amby]["windows"].get(shift["date"], []))


def extend_late_windows(ambys):
    """Copy of ambys where every window ending exactly at LATE_END_FROM ends at LATE_END_TO.
    Returns (new_ambys, number_of_windows_changed)."""
    changed = 0
    out = {}
    for name, info in ambys.items():
        windows = {}
        for date, day in info["windows"].items():
            new = []
            for a, b in day:
                if b == LATE_END_FROM:
                    b = LATE_END_TO
                    changed += 1
                new.append((a, b))
            windows[date] = normalize_windows(new)
        out[name] = {**info, "windows": windows}
    return out, changed


def late_extension_notice(changed):
    return {
        "Severity": "NOTICE",
        "Item": "Availability",
        "Issue": f"Late extension applied: {changed} availability windows ending at {fmt(LATE_END_FROM)} were extended to "
                 f"{fmt(LATE_END_TO)} (team decision, to be confirmed with the supervisor; --no-late-extension turns it off).",
    }


def print_problems(df):
    """Console summary: ERROR rows in full, counts for WARNING and NOTICE (everything is on the Problems tab)."""
    sev = df["Severity"]
    errors = df[sev == "ERROR"]
    if len(errors):
        print(errors.to_string(index=False))
    counts = ", ".join(f"{(sev == k).sum()} {k}" for k in ("WARNING", "NOTICE") if (sev == k).any())
    if counts:
        print(f"Also on the Problems tab: {counts}.")
    elif not len(errors):
        print("No problems found.")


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


def min_tours_blocker(elig, week_hrs):
    """None if some MIN_TOURS_PER_WEEK of the tours in `elig` (tours this person's availability fits) can be
    worked together under the gap rule and the daily and weekly limits. Otherwise a plain-English reason."""
    k = MIN_TOURS_PER_WEEK
    if not elig:
        return "No availability during any tour time (tour plus 15 minutes before and after)."
    if len(elig) < k:
        return f"Availability fits only {len(elig)} tour(s) (tour plus 15 minutes before and after); the minimum is {k}."

    def pick(start, chosen):
        if len(chosen) == k:
            return True
        for i in range(start, len(elig)):
            tr = elig[i]
            if any(conflict(tr, o) for o in chosen):
                continue
            if sum(mins(o) for o in chosen if o["date"] == tr["date"]) + mins(tr) > MAX_CLOCKIN_HRS * 60:
                continue
            if sum(mins(o) for o in chosen) + mins(tr) > week_hrs * 60:
                continue
            if pick(i + 1, chosen + [tr]):
                return True
        return False

    if pick(0, []):
        return None
    return (f"Availability fits {len(elig)} tours, but no {k} of them can be worked together: they overlap, are less "
            f"than {MIN_GAP_MIN} minutes apart, or go over the daily or weekly hour limit.")


def solve_schedule_for_dates(dates, ambys=None, input_issues=None, strict_min_tours=False):
    """ambys and input_issues come from availability_loader; default is the fake roster.
    input_issues (WARNING and NOTICE rows) are shown on the Problems tab; only ERROR stops the run.
    strict_min_tours: stop the run (ERROR) if anyone who must reach the minimum tours cannot."""
    dates = list(dates)
    week_hrs = weekly_cap_hrs(dates)
    if ambys is None:
        ambys = build_ambys_for_dates(dates)
    shifts = build_shifts_for_dates(dates)
    tours = [s for s in shifts if s["kind"] == "Tour"]
    desks = [s for s in shifts if s["kind"] == "Desk"]
    eligible = {s["name"]: [a for a in ambys if can_work(a, s, ambys)] for s in shifts}

    def neighbor_hint(s):
        """Availability counts for the previous and next shift of the same kind and place that day."""
        same = sorted((o for o in shifts if o["date"] == s["date"] and o["kind"] == s["kind"] and o["loc"] == s["loc"]),
                      key=lambda o: o["start"])
        i = same.index(s)
        parts = [f"{label} {span(*o['block'])}: {len(eligible[o['name']])} available"
                 for label, o in (("previous", same[i - 1] if i > 0 else None),
                                  ("next", same[i + 1] if i + 1 < len(same) else None)) if o]
        return " Neighboring shifts: " + "; ".join(parts) + "." if parts else ""

    problems = [dict(i) for i in (input_issues or [])]
    for s in shifts:
        n = len(eligible[s["name"]])
        if n < s["need"]:
            problems.append(
                {
                    "Severity": "ERROR",
                    "Item": s["name"],
                    "Issue": f"Needs {s['need']} ambys but only {n} are available for {span(*s['block'])}." + neighbor_hint(s),
                }
            )

    total_need_mins = sum(mins(s) * s["need"] for s in shifts)
    cap_mins = 0
    for name in ambys:
        weekly_mins = 0
        for date in dates:
            day_mins = sum(b - a for a, b in ambys[name]["windows"].get(date, []))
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

    tour_elig = {a: [tr for tr in tours if a in eligible[tr["name"]]] for a in ambys}
    # R7 (hard): everyone subject to the minimum who CAN reach it must get it. Who can is worked out from
    # availability alone (with the gap rule); the rest are exempt, flagged, and left for a human to decide.
    subject = [a for a in ambys if not (ambys[a]["lead"] and LEADS_EXEMPT_FROM_MIN_TOURS)]
    cannot_reach = {}
    for a in subject:
        why = min_tours_blocker(tour_elig[a], week_hrs)
        if why:
            cannot_reach[a] = why
    required = [a for a in subject if a not in cannot_reach]
    for a, why in cannot_reach.items():
        problems.append(
            {
                "Severity": "ERROR" if strict_min_tours else "WARNING",
                "Item": a,
                "Issue": f"Cannot reach the minimum of {MIN_TOURS_PER_WEEK} tours per week. {why} "
                         + ("--strict-min-tours is on, so the run stops. Fix the availability or run without it."
                            if strict_min_tours else
                            "Exempt from the minimum; the Hours tab marks this person \"needs a decision\"."),
            }
        )

    spots = len(tours) * AMBYS_PER_TOUR
    needed = len(required) * MIN_TOURS_PER_WEEK
    supply = (f"{spots} tour spots this week ({len(tours)} tours x {AMBYS_PER_TOUR}). {len(required)} ambassadors must each "
              f"have {MIN_TOURS_PER_WEEK} tours, which needs {needed} spots")
    if needed > spots:
        problems.append(
            {
                "Severity": "ERROR",
                "Item": "Tour supply",
                "Issue": f"Not enough tours for the minimum: {supply}. Short by {needed - spots} spots. Add tours, "
                         f"lower the minimum, or have fewer people subject to it.",
            }
        )
    else:
        problems.append({"Severity": "NOTICE", "Item": "Tour supply", "Issue": f"{supply}; {spots - needed} spots to spare."})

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
        df = pd.DataFrame(problems or [{"Severity": "", "Item": "", "Issue": "No problems found."}])
        with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as xl:
            df.to_excel(xl, sheet_name="Problems", index=False)
        print_problems(df)
        raise SystemExit(msg)

    if any(p["Severity"] == "ERROR" for p in problems):
        write_and_exit("\nPre-check found errors, so no schedule was built. See the Problems tab.")

    model = cp_model.CpModel()
    x = {(a, s["name"]): model.NewBoolVar(f"{a}|{s['name']}") for s in shifts for a in eligible[s["name"]]}

    for s in shifts:
        model.Add(sum(x[a, s["name"]] for a in eligible[s["name"]]) == s["need"])

    total = {}
    for a in ambys:
        mine = [s for s in shifts if (a, s["name"]) in x]
        for i, s1 in enumerate(mine):
            for s2 in mine[i + 1 :]:
                if conflict(s1, s2):
                    model.Add(x[a, s1["name"]] + x[a, s2["name"]] <= 1)
        total[a] = sum(x[a, s["name"]] * mins(s) for s in mine)
        model.Add(total[a] <= week_hrs * 60)
        for date in dates:
            day_mine = [s for s in mine if s["date"] == date]
            model.Add(sum(x[a, s["name"]] * mins(s) for s in day_mine) <= MAX_CLOCKIN_HRS * 60)

    busiest = model.NewIntVar(0, week_hrs * 60, "busiest")
    for a in ambys:
        model.Add(total[a] <= busiest)

    # R7 (hard): everyone in `required` gets at least MIN_TOURS_PER_WEEK tours. The tours beyond the minimum
    # are spread as evenly as possible among them.
    tour_count = {a: sum(x[a, tr["name"]] for tr in tour_elig[a]) for a in ambys}
    for a in required:
        model.Add(tour_count[a] >= MIN_TOURS_PER_WEEK)
    most = model.NewIntVar(0, len(tours), "most_tours")
    fewest = model.NewIntVar(0, len(tours), "fewest_tours")
    for a in required:
        model.Add(tour_count[a] <= most)
        model.Add(tour_count[a] >= fewest)
    spread = most - fewest if required else 0

    lead_tours = sum(
        x[a, s["name"]]
        for a in ambys
        if ambys[a]["lead"]
        for s in tours
        if (a, s["name"]) in x
    )
    # Lexicographic priorities through weights, highest first: leads off tours, then the spread in tour
    # counts, then the busiest person's hours.
    w_spread = week_hrs * 60 + 1
    w_lead = w_spread * (len(tours) + 1)
    model.Minimize(lead_tours * w_lead + spread * w_spread + busiest)

    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = SOLVER_TIME_LIMIT_SEC
    status = solver.Solve(model)
    if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        problems.append(
            {
                "Severity": "ERROR",
                "Item": "Solver",
                "Issue": f"Every shift has enough available ambys on its own, but no combination satisfies all rules at once (gaps, hour caps, overlaps, "
                         f"or the minimum of {MIN_TOURS_PER_WEEK} tours for everyone who can reach it). Try adjusting availability or a cap.",
            }
        )
        write_and_exit("\nNo valid schedule found. See the Problems tab.")

    assigned = {s["name"]: [a for a in eligible[s["name"]] if solver.Value(x[a, s["name"]])] for s in shifts}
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
        free, busy = [], []
        for a in eligible[tr["name"]]:
            if a in names:
                continue
            week_hours = sum(mins(o) for o in my_shifts[a])
            same_day_hours = sum(mins(o) for o in my_shifts[a] if o["date"] == tr["date"])
            if any(conflict(tr, o) for o in my_shifts[a]):
                busy.append((a, week_hours))
            elif same_day_hours + mins(tr) <= MAX_CLOCKIN_HRS * 60 and week_hours + mins(tr) <= week_hrs * 60:
                free.append((a, week_hours))

        def ranked(pairs):
            """Fewest hours that week first; leads last, marked."""
            pairs = sorted(pairs, key=lambda p: (ambys[p[0]]["lead"], p[1], p[0]))
            return [f"{a} (lead)" if ambys[a]["lead"] else a for a, _ in pairs]

        sched_rows.append(
            {
                "Date": tr["date"],
                "Tour": tr["name"],
                "Tour time": span(tr["start"], tr["end"]),
                "Scheduled block": span(*tr["block"]),
                "Amby 1": names[0],
                "Amby 2": names[1],
                "Can cover (free)": ", ".join(ranked(free)),
                "Also available (busy)": ", ".join(ranked(busy)),
                "Check-in window": span(*w),
                "Check-in by (SVC desk)": ", ".join(dict.fromkeys(cover)),
            }
        )
        backups = [a for a, _ in sorted(free, key=lambda p: (p[1], p[0])) if not ambys[a]["lead"]]
        backup_rows.append(
            {
                "Date": tr["date"],
                "Tour": tr["name"],
                "Tour time": span(tr["start"], tr["end"]),
                "Could cover (free, available, not a lead)": ", ".join(backups),
            }
        )

    for d in desks:
        desk_rows.append(
            {
                "Date": d["date"],
                "Location": d["loc"],
                "Shift": span(d["start"], d["end"]),
                "Amby": assigned[d["name"]][0],
                "Duties": d["note"],
            }
        )

    def tour_target(a):
        """('yes'|'needs a decision'|'n/a (lead)', reason). Required people always get 'yes' (hard constraint)."""
        if a in cannot_reach:
            return "needs a decision", cannot_reach[a]
        if a not in required:
            return "n/a (lead)", ""
        return "yes", ""

    targets = {a: tour_target(a) for a in ambys}
    hours = pd.DataFrame(
        [
            {
                "Amby": a,
                "Lead": ambys[a]["lead"],
                "Tours": sum(1 for s in my_shifts[a] if s["kind"] == "Tour"),
                "Desk shifts": sum(1 for s in my_shifts[a] if s["kind"] == "Desk"),
                "Tour-block hrs": sum(mins(s) for s in my_shifts[a] if s["kind"] == "Tour") / 60,
                "Desk hrs": sum(mins(s) for s in my_shifts[a] if s["kind"] == "Desk") / 60,
                "Total hrs": sum(mins(s) for s in my_shifts[a]) / 60,
                "Weekly cap check": sum(mins(s) for s in my_shifts[a]) <= week_hrs * 60,
                "Tours target met": targets[a][0],
                "Reason if not": targets[a][1],
            }
            for a in ambys
        ]
    )

    n_subject = len(subject)
    problems.append(
        {
            "Severity": "WARNING" if cannot_reach else "NOTICE",
            "Item": "Minimum tours",
            "Issue": f"{len(required)} of {n_subject} ambassadors subject to the minimum have at least {MIN_TOURS_PER_WEEK} tours (required). "
                     f"{len(cannot_reach)} cannot reach it and need a decision; see their rows above and the Hours tab."
                     if cannot_reach else f"All {n_subject} ambassadors subject to the minimum have at least {MIN_TOURS_PER_WEEK} tours.",
        }
    )

    problem_df = pd.DataFrame(problems or [{"Severity": "", "Item": "", "Issue": "No problems found."}])
    return sched_rows, backup_rows, desk_rows, hours, problem_df


LEGEND = [
    ("Can cover (free)", "People who are available for the whole tour, including the 15 minutes before and after, and are not working anything else around that time. Adding this tour would not push them over their daily or weekly hour limit."),
    ("Also available (busy)", "People who are available for that time but are already working another shift then. They could only take the tour if someone covers their other shift (a swap)."),
    ("(lead)", "The person is a committee lead. Leads are kept off tours when possible, so they are listed last in each group."),
    ("Order of names", "In each list, the people with the fewest hours that week come first."),
    ("When someone calls out", "1) Ask the people in Can cover (free), from the first name down. 2) If nobody can, ask the leads in that list. 3) If still nobody, look at Also available (busy) and arrange a swap."),
]


def parse_args(argv):
    parser = argparse.ArgumentParser(description="Build a weekly ambassador schedule.")
    parser.add_argument("--availability", metavar="XLSX", help="availability workbook (keep real files in data/); needs --start")
    parser.add_argument("--start", metavar="YYYY-MM-DD", help="a Monday; the week to schedule (default 2026-11-02 when only --days is given)")
    parser.add_argument("--days", type=int, metavar="N", help=f"number of days from --start, 1 to 7 (default {DEFAULT_DAYS}, Monday to Saturday)")
    parser.add_argument("--no-late-extension", action="store_true",
                        help=f"do not extend windows ending at {fmt(LATE_END_FROM)} to {fmt(LATE_END_TO)}")
    parser.add_argument("--strict-min-tours", action="store_true",
                        help=f"stop the run if anyone cannot reach the minimum of {MIN_TOURS_PER_WEEK} tours (default: list them and exempt them)")
    args = parser.parse_args(argv)
    if args.availability and not args.start:
        parser.error("--availability needs --start (the Monday of the week to schedule)")
    if args.days is not None and not 1 <= args.days <= 7:
        parser.error("--days must be between 1 and 7")
    if args.days is not None and not args.start:
        args.start = DEFAULT_WEEK_DATES[0]
    if args.start:
        try:
            first = datetime.strptime(args.start, "%Y-%m-%d").date()
        except ValueError:
            parser.error(f"--start {args.start!r} is not a date in YYYY-MM-DD form")
        if first.weekday() != 0:
            parser.error(f"--start {args.start} is a {first:%A}; it must be a Monday")
        args.dates = week_dates(first, args.days or DEFAULT_DAYS)
    else:
        args.dates = DEFAULT_WEEK_DATES
    return args


def main(argv=()):
    args = parse_args(list(argv))
    ambys, input_issues = None, []
    if args.availability:
        try:
            loaded = load_availability(args.availability, args.dates)
        except (AvailabilityFileError, OSError) as e:
            raise SystemExit(f"Cannot use the availability file: {e}")
        ambys, input_issues = loaded["ambys"], loaded["issues"]
        print(f"Read {len(ambys)} ambassadors from the availability file.")
    if ambys is None:
        ambys = build_ambys_for_dates(args.dates)
    if not args.no_late_extension:
        ambys, changed = extend_late_windows(ambys)
        if changed:
            input_issues = input_issues + [late_extension_notice(changed)]
    sched_rows, backup_rows, desk_rows, hours, problem_df = solve_schedule_for_dates(args.dates, ambys, input_issues, args.strict_min_tours)

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as xl:
        pd.DataFrame(sched_rows).to_excel(xl, sheet_name="Schedule", index=False)
        pd.DataFrame(desk_rows).to_excel(xl, sheet_name="Front Desk", index=False)
        pd.DataFrame(backup_rows).to_excel(xl, sheet_name="Backups", index=False)
        hours.to_excel(xl, sheet_name="Hours", index=False)
        problem_df.to_excel(xl, sheet_name="Problems", index=False)
        for ws in xl.book.worksheets:
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = max(len(str(c.value or "")) for c in col) + 3
        pd.DataFrame(LEGEND, columns=["Term", "Meaning"]).to_excel(xl, sheet_name="Legend", index=False)
        legend = xl.book["Legend"]
        legend.column_dimensions["A"].width = 26
        legend.column_dimensions["B"].width = 100
        for row in legend.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")

    print(f"Scheduled {len(sched_rows)} tours and {len(desk_rows)} desk shifts for {args.dates[0]} to {args.dates[-1]}; "
          f"busiest ambassador {hours['Total hrs'].max():g}h.")
    print_problems(problem_df)
    print(f"Saved {OUTPUT_FILE}")


if __name__ == "__main__":
    import sys

    main(sys.argv[1:])