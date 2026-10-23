"""
Ambassador scheduling prototype (STEP 1: tours only, one day, fake data).

Run:  python prototype_scheduler.py
Needs: pip install ortools pandas openpyxl

What it does
  - builds every tour for one day (individual hourly 9am-4pm, groups 9:30/11:30/1:30)
  - assigns exactly 2 ambassadors per tour, each blocked 15 min before and after
  - respects availability, no overlapping blocks, min gap between blocks,
    6-hr daily clock-in cap, weekly cap, and keeps committee leads off tours
  - writes schedule_output.xlsx with a Schedule tab, a Backups tab and a Hours tab
"""
from ortools.sat.python import cp_model
import pandas as pd

# ---------- SETTINGS (change these, not the logic) ----------
AMBYS_PER_TOUR = 2
BUFFER_MIN = 15            # scheduled this long before AND after each tour
MIN_GAP_MIN = 30           # min gap between padded blocks (see note below)
MAX_CLOCKIN_HRS = 6       # max hours in a single clock-in (used as a daily cap here)
MAX_WEEK_HRS = 20          # set to 40 for winter break
# NOTE on MIN_GAP_MIN: measured between padded blocks, because the notes say a
# 10am individual + 11:30 group is NOT allowed but 10am + 12pm is. Confirm with supervisor.

def t(hhmm):               # "9:30" -> minutes since midnight
    h, m = hhmm.split(":")
    return int(h) * 60 + int(m)

def fmt(mins):             # minutes -> "9:30am"
    h, m = divmod(mins, 60)
    return f"{(h - 1) % 12 + 1}:{m:02d}{'am' if h < 12 else 'pm'}"

# ---------- FAKE INPUTS (replace with real files later) ----------
# availability: name -> (start, end) for the day; lead = committee lead
AMBYS = {
    "Ava":    {"avail": ("8:00", "17:30"), "lead": False},
    "Ben":    {"avail": ("8:00", "17:30"), "lead": False},
    "Chloe":  {"avail": ("8:00", "14:00"), "lead": False},
    "Dev":    {"avail": ("11:00", "17:30"), "lead": False},
    "Elena":  {"avail": ("8:00", "17:30"), "lead": False},
    "Farid":  {"avail": ("9:00", "16:00"), "lead": False},
    "Grace":  {"avail": ("10:00", "17:30"), "lead": False},
    "Hugo":   {"avail": ("8:00", "17:30"), "lead": False},
    "Ivy":    {"avail": ("8:00", "17:30"), "lead": True},   # committee lead
}

tours = []
for h in range(9, 17):                                   # individual: 9am..4pm, 1 hr
    tours.append({"name": f"Individual {fmt(h*60)}", "start": h*60, "len": 60})
for g in ("9:30", "11:30", "13:30"):                     # group: 45 min
    tours.append({"name": f"Group {fmt(t(g))}", "start": t(g), "len": 45})
tours.sort(key=lambda x: x["start"])
for tr in tours:
    tr["block"] = (tr["start"] - BUFFER_MIN, tr["start"] + tr["len"] + BUFFER_MIN)

# ---------- ELIGIBILITY ----------
def can_work(amby, block):
    a_start, a_end = (t(x) for x in AMBYS[amby]["avail"])
    return a_start <= block[0] and block[1] <= a_end

eligible = {tr["name"]: [a for a in AMBYS if can_work(a, tr["block"])] for tr in tours}

# ---------- MODEL ----------
model = cp_model.CpModel()
x = {(a, tr["name"]): model.NewBoolVar(f"{a}|{tr['name']}")
     for tr in tours for a in AMBYS if a in eligible[tr["name"]]}

for tr in tours:                                         # exactly 2 per tour
    model.Add(sum(x[a, tr["name"]] for a in eligible[tr["name"]]) == AMBYS_PER_TOUR)

for a in AMBYS:
    mine = [tr for tr in tours if (a, tr["name"]) in x]
    # no two blocks closer than MIN_GAP_MIN (this also forbids overlaps)
    for i, t1 in enumerate(mine):
        for t2 in mine[i + 1:]:
            gap = t2["block"][0] - t1["block"][1]
            if gap < MIN_GAP_MIN:
                model.Add(x[a, t1["name"]] + x[a, t2["name"]] <= 1)
    mins = sum(x[a, tr["name"]] * (tr["block"][1] - tr["block"][0]) for tr in mine)
    model.Add(mins <= MAX_CLOCKIN_HRS * 60)
    model.Add(mins <= MAX_WEEK_HRS * 60)

# preferences: spread tours evenly; avoid committee leads
load = {a: sum(x[a, tr["name"]] for tr in tours if (a, tr["name"]) in x) for a in AMBYS}
busiest = model.NewIntVar(0, len(tours), "busiest")
for a in AMBYS:
    model.Add(load[a] <= busiest)
lead_use = sum(load[a] for a in AMBYS if AMBYS[a]["lead"])
model.Minimize(busiest * 10 + lead_use * 100)

solver = cp_model.CpSolver()
solver.parameters.max_time_in_seconds = 20
status = solver.Solve(model)
if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
    raise SystemExit("No valid schedule found. Check availability vs. tour times.")

# ---------- OUTPUT ----------
sched_rows, backup_rows = [], []
for tr in tours:
    assigned = [a for a in eligible[tr["name"]] if solver.Value(x[a, tr["name"]])]
    # backups: available for the whole block, not already on this tour, not a lead
    # (does not yet check conflicts with their other shifts; add that in a later step)
    backups = [a for a in eligible[tr["name"]] if a not in assigned and not AMBYS[a]["lead"]]
    when = f"{fmt(tr['start'])}-{fmt(tr['start'] + tr['len'])}"
    block = f"{fmt(tr['block'][0])}-{fmt(tr['block'][1])}"
    sched_rows.append({"Tour": tr["name"], "Tour time": when, "Scheduled block": block,
                       "Amby 1": assigned[0], "Amby 2": assigned[1]})
    backup_rows.append({"Tour": tr["name"], "Tour time": when, "Could cover": ", ".join(backups)})

hours = pd.DataFrame([{"Amby": a, "Lead": AMBYS[a]["lead"],
                       "Tours": solver.Value(load[a]),
                       "Tour-block hrs": sum(solver.Value(x[a, tr["name"]]) *
                                             (tr["block"][1] - tr["block"][0])
                                             for tr in tours if (a, tr["name"]) in x) / 60}
                      for a in AMBYS])

with pd.ExcelWriter("schedule_output.xlsx", engine="openpyxl") as xl:
    pd.DataFrame(sched_rows).to_excel(xl, sheet_name="Schedule", index=False)
    pd.DataFrame(backup_rows).to_excel(xl, sheet_name="Backups", index=False)
    hours.to_excel(xl, sheet_name="Hours", index=False)
    for ws in xl.book.worksheets:
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = max(len(str(c.value or "")) for c in col) + 3

print(pd.DataFrame(sched_rows).to_string(index=False))
print("\n", hours.to_string(index=False))
print("\nSaved schedule_output.xlsx")
