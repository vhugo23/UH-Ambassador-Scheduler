"""
Ambassador scheduling prototype (STEP 2: tours + front desk, one day, fake data).
 
Run:  python prototype_scheduler.py
Needs: pip install ortools pandas openpyxl
 
What it does
  - builds every shift for one day: tours (2 ambys each, 15 min before/after),
    WC front desk and SVC front desk (1 amby each, openers/closers noted)
  - PRE-CHECK: before solving, reports any shift with too few available ambys,
    plus total staffing capacity vs. need, plus check-in windows nobody covers
  - respects availability, no overlapping shifts, min gap between tours,
    6-hr daily clock-in cap, weekly cap, and keeps committee leads off tours
  - check-in for each tour is handled by the SVC desk amby (listed in output)
  - writes schedule_output.xlsx: Schedule, Front Desk, Backups, Hours, Problems
"""
from ortools.sat.python import cp_model
import pandas as pd
 
# ---------- SETTINGS (change these, not the logic) ----------
AMBYS_PER_TOUR = 2
BUFFER_MIN = 15            # scheduled this long before AND after each tour
MIN_GAP_MIN = 30           # min gap between two tours' padded blocks (see note below)
CHECKIN_BEFORE_MIN = 60    # check-in opens this long before the tour...
CHECKIN_END_MIN = 15       # ...and ends this long before it (10am tour = 9:00-9:45)
MAX_CLOCKIN_HRS = 6        # max hours in a single clock-in (used as a daily cap here)
MAX_WEEK_HRS = 20          # set to 40 for winter break
# NOTE on MIN_GAP_MIN: measured between padded blocks, because the notes say a
# 10am individual + 11:30 group is NOT allowed but 10am + 12pm is. Confirm with supervisor.
 
def t(hhmm):               # "9:30" -> minutes since midnight
    h, m = hhmm.split(":")
    return int(h) * 60 + int(m)
 
def fmt(mins):             # minutes -> "9:30am"
    h, m = divmod(mins, 60)
    return f"{(h - 1) % 12 + 1}:{m:02d}{'am' if h < 12 else 'pm'}"
 
def span(a, b):
    return f"{fmt(a)}-{fmt(b)}"
 
# ---------- FAKE INPUTS (replace with real files later) ----------
AMBYS = {
    "Ava":    {"avail": ("8:00", "17:30"), "lead": False},
    "Ben":    {"avail": ("8:00", "17:30"), "lead": False},
    "Chloe":  {"avail": ("8:00", "14:00"), "lead": False},
    "Dev":    {"avail": ("11:00", "17:30"), "lead": False},
    "Elena":  {"avail": ("8:00", "17:30"), "lead": False},
    "Farid":  {"avail": ("9:00", "16:00"), "lead": False},
    "Grace":  {"avail": ("10:00", "17:30"), "lead": False},
    "Hugo":   {"avail": ("8:00", "17:30"), "lead": False},
    "Ivy":    {"avail": ("8:00", "17:30"), "lead": True},    # committee lead
    "Jonah":  {"avail": ("8:00", "17:30"), "lead": False},
    "Kai":    {"avail": ("8:00", "17:30"), "lead": False},
    "Luna":   {"avail": ("8:00", "17:30"), "lead": False},
}
 
DESK_SHIFTS = {            # location -> list of (start, end)
    "WC":  [("8:00", "11:00"), ("11:00", "14:00"), ("14:00", "17:00")],
    "SVC": [("8:30", "11:30"), ("11:30", "14:30"), ("14:30", "17:30")],
}
 
# ---------- BUILD SHIFTS ----------
shifts = []
def add_tour(kind, start, length):
    shifts.append({"name": f"{kind} {fmt(start)}", "kind": "Tour", "loc": kind,
                   "start": start, "end": start + length, "need": AMBYS_PER_TOUR,
                   "block": (start - BUFFER_MIN, start + length + BUFFER_MIN), "note": ""})
 
for h in range(9, 17):                                   # individual: 9am..4pm, 1 hr
    add_tour("Individual", h * 60, 60)
for g in ("9:30", "11:30", "13:30"):                     # group: 45 min
    add_tour("Group", t(g), 45)
for loc, times in DESK_SHIFTS.items():
    for i, (s, e) in enumerate(times):
        note = "Opens " + loc if i == 0 else ("Closes " + loc if i == len(times) - 1 else "")
        shifts.append({"name": f"{loc} desk {fmt(t(s))}", "kind": "Desk", "loc": loc,
                       "start": t(s), "end": t(e), "need": 1,
                       "block": (t(s), t(e)), "note": note})
shifts.sort(key=lambda s: (s["start"], s["kind"]))
by_name = {s["name"]: s for s in shifts}
tours = [s for s in shifts if s["kind"] == "Tour"]
desks = [s for s in shifts if s["kind"] == "Desk"]
 
def can_work(amby, sh):
    a_start, a_end = (t(x) for x in AMBYS[amby]["avail"])
    return a_start <= sh["block"][0] and sh["block"][1] <= a_end
 
eligible = {s["name"]: [a for a in AMBYS if can_work(a, s)] for s in shifts}
 
def conflict(s1, s2):
    """True if one amby cannot work both shifts."""
    need = MIN_GAP_MIN if (s1["kind"] == "Tour" and s2["kind"] == "Tour") else 0
    gap = max(s2["block"][0] - s1["block"][1], s1["block"][0] - s2["block"][1])
    return gap < need
 
def mins(s):
    return s["block"][1] - s["block"][0]
 
# ---------- PRE-CHECK (runs before solving) ----------
problems = []
for s in shifts:
    n = len(eligible[s["name"]])
    if n < s["need"]:
        problems.append({"Severity": "ERROR", "Item": s["name"],
                         "Issue": f"Needs {s['need']} ambys but only {n} are available "
                                  f"for {span(*s['block'])}."})
 
need_mins = sum(mins(s) * s["need"] for s in shifts)
cap_mins = 0
for a, info in AMBYS.items():
    window = t(info["avail"][1]) - t(info["avail"][0])
    cap_mins += min(window, MAX_CLOCKIN_HRS * 60, MAX_WEEK_HRS * 60)
if need_mins > cap_mins:
    problems.append({"Severity": "ERROR", "Item": "Overall staffing",
                     "Issue": f"Shifts need {need_mins/60:.1f} ambassador-hours but the hour caps "
                              f"allow at most {cap_mins/60:.1f}. Add ambys or lift a cap."})
 
svc_open = min(t(s) for s, _ in DESK_SHIFTS["SVC"])
checkins = {}
for tr in tours:
    w = (tr["start"] - CHECKIN_BEFORE_MIN, tr["start"] - CHECKIN_END_MIN)
    checkins[tr["name"]] = w
    if w[0] < svc_open:
        problems.append({"Severity": "NOTICE", "Item": f"Check-in for {tr['name']}",
                         "Issue": f"Check-in window {span(*w)} starts before SVC opens at "
                                  f"{fmt(svc_open)}. Confirm who covers it."})
 
def write_and_exit(msg):
    df = pd.DataFrame(problems or [{"Severity": "", "Item": "", "Issue": "No problems found."}])
    with pd.ExcelWriter("schedule_output.xlsx", engine="openpyxl") as xl:
        df.to_excel(xl, sheet_name="Problems", index=False)
    print(df.to_string(index=False))
    raise SystemExit(msg)
 
if any(p["Severity"] == "ERROR" for p in problems):
    write_and_exit("\nPre-check found errors, so no schedule was built. See the Problems tab.")
 
# ---------- MODEL ----------
model = cp_model.CpModel()
x = {(a, s["name"]): model.NewBoolVar(f"{a}|{s['name']}")
     for s in shifts for a in eligible[s["name"]]}
 
for s in shifts:                                         # staff every shift
    model.Add(sum(x[a, s["name"]] for a in eligible[s["name"]]) == s["need"])
 
total = {}
for a in AMBYS:
    mine = [s for s in shifts if (a, s["name"]) in x]
    for i, s1 in enumerate(mine):
        for s2 in mine[i + 1:]:
            if conflict(s1, s2):
                model.Add(x[a, s1["name"]] + x[a, s2["name"]] <= 1)
    total[a] = sum(x[a, s["name"]] * mins(s) for s in mine)
    model.Add(total[a] <= MAX_CLOCKIN_HRS * 60)
    model.Add(total[a] <= MAX_WEEK_HRS * 60)
 
# preferences: spread hours evenly; avoid committee leads on tours
busiest = model.NewIntVar(0, MAX_CLOCKIN_HRS * 60, "busiest")
for a in AMBYS:
    model.Add(total[a] <= busiest)
lead_tours = sum(x[a, s["name"]] for a in AMBYS if AMBYS[a]["lead"]
                 for s in tours if (a, s["name"]) in x)
model.Minimize(busiest + lead_tours * 500)
 
solver = cp_model.CpSolver()
solver.parameters.max_time_in_seconds = 30
status = solver.Solve(model)
if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
    problems.append({"Severity": "ERROR", "Item": "Solver",
                     "Issue": "Every shift has enough available ambys on its own, but no combination "
                              "satisfies all rules at once (gaps, hour caps, overlaps). Try lifting a "
                              "cap or adding availability."})
    write_and_exit("\nNo valid schedule found. See the Problems tab.")
 
assigned = {s["name"]: [a for a in eligible[s["name"]] if solver.Value(x[a, s["name"]])] for s in shifts}
my_shifts = {a: [s for s in shifts if a in assigned[s["name"]]] for a in AMBYS}
 
# ---------- OUTPUT ----------
sched_rows, backup_rows, desk_rows = [], [], []
for tr in tours:
    w = checkins[tr["name"]]
    cover = [a for d in desks if d["loc"] == "SVC" and d["start"] < w[1] and w[0] < d["end"]
             for a in assigned[d["name"]]]
    names = assigned[tr["name"]]
    sched_rows.append({"Tour": tr["name"], "Tour time": span(tr["start"], tr["end"]),
                       "Scheduled block": span(*tr["block"]),
                       "Amby 1": names[0], "Amby 2": names[1],
                       "Check-in window": span(*w),
                       "Check-in by (SVC desk)": ", ".join(dict.fromkeys(cover))})
    backups = []
    for a in eligible[tr["name"]]:
        if a in names or AMBYS[a]["lead"]:
            continue
        if any(conflict(tr, o) for o in my_shifts[a]):
            continue
        if (sum(mins(o) for o in my_shifts[a]) + mins(tr)) > MAX_CLOCKIN_HRS * 60:
            continue
        backups.append(a)
    backup_rows.append({"Tour": tr["name"], "Tour time": span(tr["start"], tr["end"]),
                        "Could cover (free, available, not a lead)": ", ".join(backups)})
 
for d in desks:
    desk_rows.append({"Location": d["loc"], "Shift": span(d["start"], d["end"]),
                      "Amby": assigned[d["name"]][0], "Duties": d["note"]})
 
hours = pd.DataFrame([{"Amby": a, "Lead": AMBYS[a]["lead"],
                       "Tours": sum(1 for s in my_shifts[a] if s["kind"] == "Tour"),
                       "Desk shifts": sum(1 for s in my_shifts[a] if s["kind"] == "Desk"),
                       "Tour-block hrs": sum(mins(s) for s in my_shifts[a] if s["kind"] == "Tour") / 60,
                       "Desk hrs": sum(mins(s) for s in my_shifts[a] if s["kind"] == "Desk") / 60,
                       "Total hrs": sum(mins(s) for s in my_shifts[a]) / 60} for a in AMBYS])
 
problem_df = pd.DataFrame(problems or [{"Severity": "", "Item": "", "Issue": "No problems found."}])
 
with pd.ExcelWriter("schedule_output.xlsx", engine="openpyxl") as xl:
    pd.DataFrame(sched_rows).to_excel(xl, sheet_name="Schedule", index=False)
    pd.DataFrame(desk_rows).to_excel(xl, sheet_name="Front Desk", index=False)
    pd.DataFrame(backup_rows).to_excel(xl, sheet_name="Backups", index=False)
    hours.to_excel(xl, sheet_name="Hours", index=False)
    problem_df.to_excel(xl, sheet_name="Problems", index=False)
    for ws in xl.book.worksheets:
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = max(len(str(c.value or "")) for c in col) + 3
 
print(pd.DataFrame(sched_rows).to_string(index=False))
print("\n", pd.DataFrame(desk_rows).to_string(index=False))
print("\n", hours.to_string(index=False))
print("\n", problem_df.to_string(index=False))
print("\nSaved schedule_output.xlsx")