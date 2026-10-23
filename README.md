# UH Ambassador Scheduler

A Python tool that builds a weekly schedule for university ambassadors. Give it the tour schedule and each ambassador's availability, and it produces an Excel workbook showing who works every tour, front desk shift, opening, closing and check-in, plus a list of ambassadors who could cover each tour as a backup.

**Status:** working prototype on **fake data only**. It has not been run on real availability yet. The first fall test is targeted for the first week of November 2026, and the winter schedule follows.

**Built with AI assistance.** Much of the code and many of the tests were written with Claude and then reviewed by the team. Please review changes critically, especially tests.

## What it does

For each day in the schedule, the script:

- Staffs every **tour** with 2 ambassadors, scheduled 15 minutes before and 15 minutes after the tour.
- Staffs the **WC** (Welcome Center) and **SVC** (Stadium Visitor Center) front desk shifts with 1 ambassador each, and marks who **opens** and who **closes**.
- Assigns **check-in** for each tour to the ambassador on the SVC desk, and shows the check-in window (1 hour before the tour until 15 minutes before).
- Keeps everyone inside their availability, with no overlapping shifts and at least a 30-minute gap between tours.
- Enforces a **6-hour daily limit** and a **weekly hour cap**: 20 hours during the semester, 40 during winter and summer break.
- Keeps committee leads off tours whenever possible.
- Spreads hours evenly across ambassadors.
- Runs a **pre-check** before solving. If a shift has too few available ambassadors, or total demand exceeds what the caps allow, it stops and explains the problem in plain language instead of producing a broken schedule.

### The output workbook

Running the script writes `schedule_output.xlsx` with these tabs:

| Tab | What it shows |
| --- | --- |
| Schedule | Every tour: date, time, padded block, both ambassadors, check-in window, and who covers check-in |
| Front Desk | Every WC and SVC shift with the ambassador and Opens/Closes duties |
| Backups | For each tour, ambassadors who are available, free at that time, under their hour caps, and not committee leads |
| Hours | Per ambassador: tours, desk shifts, hours by type, total hours, and a weekly cap check |
| Problems | ERROR rows (the schedule could not be built) and NOTICE rows (things a person should confirm) |

## Quick start (Windows)

You need Python 3.11 or newer. Check with `python --version`.

```
git clone https://github.com/vhugo23/UH-Ambassador-Scheduler.git
cd UH-Ambassador-Scheduler
pip install ortools pandas openpyxl pytest
python prototype_scheduler.py
```

Then open `schedule_output.xlsx`. Close it in Excel before running the script again, or Windows will block the file from being overwritten.

The script currently uses 12 invented ambassadors and a short fake week, defined inside `prototype_scheduler.py`. The dates it runs on are set near the top of the file.

## Running the tests

```
python -m pytest -q
```

The tests check, on generated schedules: 2 ambassadors per tour, availability, no overlaps, the 30-minute gap, leads off tours, the hour caps, valid Backups, and clear error messages when a week is impossible. They currently take around 40 seconds (a known issue: one fixture ignores the shorter solver time limit used in tests).

Useful variations:

```
python -m pytest -x -q          # stop at the first failure
python -m pytest -k backups -q  # run only tests with "backups" in the name
```

## Settings

All numbers live near the top of `prototype_scheduler.py`. Change them there, not inside the logic.

| Setting | Meaning | Current value |
| --- | --- | --- |
| `AMBYS_PER_TOUR` | Ambassadors per tour | 2 |
| `BUFFER_MIN` | Minutes scheduled before and after each tour | 15 |
| `MIN_GAP_MIN` | Minimum gap between two tours' padded blocks | 30 |
| `CHECKIN_BEFORE_MIN`, `CHECKIN_END_MIN` | Check-in runs from 60 to 15 minutes before the tour | 60, 15 |
| `MAX_CLOCKIN_HRS` | Maximum hours in one day (stand-in for "single clock-in") | 6 |
| `SEMESTER_WEEK_HRS` | Weekly cap during the semester | 20 |
| `BREAK_WEEK_HRS` | Weekly cap during winter and summer break | 40 |
| `BREAK_PERIODS` | Dates of breaks | **Placeholders, not confirmed** |
| `SOLVER_TIME_LIMIT_SEC` | How long the solver may search | 30 |

The weekly cap is chosen automatically from the dates. If any date falls outside a listed break, the stricter 20-hour cap applies, so a wrong break date can only make the schedule more cautious. Pass one work week (at most 7 dates) at a time.

## How it works, briefly

Scheduling is a constraint problem, so instead of writing if/else logic for every case, we describe the rules to Google's **OR-Tools CP-SAT** solver and it finds a schedule that satisfies all of them. The flow is:

1. Build every shift for the date range (tours and desk shifts).
2. Work out who is available for each shift.
3. **Pre-check:** report shifts with too few available ambassadors, total hours demanded vs. allowed, and check-in windows that start before SVC opens.
4. If there are no errors, build the model and solve it. If no schedule satisfies every rule, report that in the Problems tab.
5. Write the workbook.

The solver never quietly breaks a hard rule. If the rules cannot all be met, you get a Problems message, not a bad schedule.

## Project files

| File | Purpose |
| --- | --- |
| `prototype_scheduler.py` | The whole scheduler (one file for now) |
| `tests/` | pytest tests and shared test setup |
| `PRD.md` | The master requirements document: every rule, open question, assumption and the backlog |
| `CLAUDE.md` | Short instructions for AI agents working in this repo |
| `.gitignore` | Keeps virtual environments, generated Excel files and the `data/` folder out of Git |

**Read `PRD.md` before changing anything.** It lists every rule with an ID (R1 to R14), what is still unknown (Q1 to Q18), what is built and what is planned.

## What is not built yet

- Reading real availability and tour files (planned layouts are in `PRD.md`, Section 7)
- The minimum of 2 tours per ambassador per week (waiting on a supervisor answer)
- Committee duties, office hours, and the committee leads' weekly meeting
- Comparing output against the previous week's Teams schedule
- Group tour staffing based on group size
- Real break dates

The full backlog with priorities is in `PRD.md`, Section 10.

## Known limitations

- All data is fake. Nothing here has been validated against a real schedule.
- Break dates are placeholders until the supervisor confirms them.
- The 6-hour limit is applied as a daily total, which is stricter than the real "single clock-in" rule.
- A six-hour front desk stretch with no break is allowed by the rules. Whether that is acceptable is an open question.
- The 9:00am tour's check-in window (8:00 to 8:45) starts before SVC opens at 8:30. The script flags it as a notice and does not decide who covers it.

## Contributing

This project is worked on in parallel by three people and several AI tools, so a few habits keep it from breaking.

1. `git pull` before you start.
2. Claim a backlog item in `PRD.md` Section 10 (write your name in the Owner column).
3. Work on a branch, one per item: `git switch -c i-03-file-loader`.
4. Run `python -m pytest -q` and `python prototype_scheduler.py` before committing, and read the output yourself.
5. Update `PRD.md` in the same commit if you change a rule, assumption, status or setting.
6. Open a pull request on GitHub and ask a teammate to review it before merging.

Do not relax a hard rule to make a schedule fit. Report the conflict instead. If you are unsure what a rule means, add it to the open questions in `PRD.md` rather than guessing.

## Privacy

The repository is **private** and must stay that way. Ambassador names, availability and schedules are personal information.

- Never commit real data. Real files go in a `data/` folder, which is ignored by Git.
- Use fake data when asking any AI tool for help.
- Do not put passwords, keys or tokens in the repo, and do not share account logins between teammates.

## Troubleshooting

| Problem | Fix |
| --- | --- |
| `No module named ortools` (or pandas, pytest) | Run `pip install ortools pandas openpyxl pytest`. In VS Code, make sure the selected interpreter is the Python you installed them into (Ctrl+Shift+P, then "Python: Select Interpreter") |
| `PermissionError` when running the script | Close `schedule_output.xlsx` in Excel and run again |
| `pip` or `python` not recognized | Install Python from python.org and tick "Add Python to PATH", then reopen VS Code |
| The script stops with "Pre-check found errors" | Open the Problems tab; it names the shift and what is missing |
| `git status` lists `.venv` or `.xlsx` files | Your `.gitignore` is missing or misnamed. Fix it before committing |
| Tests are slow | Known issue, see the testing section above |

## Contacts and ownership

Project team: three student ambassadors. Requirements come from the Ambassador program supervisor. Committee-lead meeting times come from DeWayne, and Tirth exports the weekly Teams schedule. See `PRD.md`, Section 16.
