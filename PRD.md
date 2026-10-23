# Ambassador Scheduling Automation: Master PRD

Last updated: 2026-10-23 · Target for working fall version: first week of November 2026 · Winter deployment follows

## 0. How to use this document

This is the single source of truth for the project. It is written for the three human teammates and for every AI agent working in this repo (Claude Code, Claude chat, or any other tool).

- **Agents:** read this whole file before changing code. Do not invent rules. Every rule below is tagged with where it came from. If something is unclear or missing, add it to Section 6 (Open Questions) and ask a human instead of guessing.
- **Humans:** when a decision is made (for example, a supervisor answers an open question), update this file in the same commit as the code change.
- **Source priority when things conflict:** (1) the supervisor's original notes (quoted in Section 4 and 5), (2) decisions in Section 15, (3) assumptions in Section 6, (4) agent suggestions.
- **Status tags used below:** `[DONE]` built and tested, `[NEXT]` start here, `[BACKLOG]` wanted, `[IDEA]` proposed by us, not requested by the supervisor, `[BLOCKED]` waiting on information.

## 1. Project summary

A Python script that takes (1) every ambassador's availability and (2) the tour schedule, and produces a schedule document containing:

1. The ambassadors assigned to each shift (tours, front desks, opening, closing, check-in, with remaining hours as office and committee time).
2. For every tour, the list of ambassadors who could cover it (backup or replacement). For group tours, the list is everyone who could do the tour, because the number of people assigned depends on group size.

The script is first validated on fall schedules, then deployed for the winter schedule. During winter break ambassadors may work full time (40 hours), so the weekly cap must be a setting, not a hard-coded number.

Tool choice: Python, Google OR-Tools CP-SAT (constraint solver), pandas, openpyxl. All free.

## 2. Current status (update this section every time something ships)

| Area | Status | Notes |
| --- | --- | --- |
| Single-day tour scheduling (2 per tour, 15-min buffers) | `[DONE]` | In `prototype_scheduler.py` |
| Front desk shifts (WC and SVC), opener/closer labels | `[DONE]` | 1 ambassador per desk shift (assumption A1) |
| Check-in assignment to SVC desk ambassador | `[DONE]` | Reported per tour; window assumption A3 |
| Pre-check (shifts with too few available ambys, total capacity vs need) | `[DONE]` | Writes Problems tab and stops before solving |
| Backups tab (free, available, non-lead ambassadors) | `[DONE]` | Respects conflicts and hour caps |
| Excel output (Schedule, Front Desk, Backups, Hours, Problems, Legend) | `[DONE]` | Plain formatting |
| Multi-day week with period-based weekly cap (20h semester, 40h break) | `[DONE]` | Cap chosen from dates; break dates unconfirmed (Q15). `weekly_cap_hrs` rejects empty or over-7-date lists. pytest tests in `tests/` (rule-checking helper, Backups, cap edge cases; solver limit 5s in tests). The 2-tours-per-week minimum (R7) is a hard rule for everyone who can reach it (I-02; team answer to Q3, supervisor to confirm) |
| Availability input (I-03, in progress) | `[NEXT]` | `availability_loader.py` reads the real workbook; `prototype_scheduler.py --availability <xlsx> --start <Monday>` schedules Monday to Saturday from it (several windows per day, lead flag from peach highlight, loader issues on the Problems tab). Tested on synthetic workbooks only; not yet run on the real file. Tours still come from the built-in pattern (no tours file yet) |
| Committee duties and committee-lead meeting | `[BLOCKED]` | Times come from committee leads and DeWayne |
| Winter configuration | `[BLOCKED]` | Final tour dates not yet known |

With no options the script uses **fake** data (12 invented ambassadors). Real availability is loaded only when `--availability` points at a file in `data/`; none has been committed.

## 3. Glossary

| Term | Meaning |
| --- | --- |
| amby | ambassador (the staff being scheduled) |
| WC | Welcome Center front desk location |
| SVC | Stadium Visitor Center front desk location |
| Individual tour | 1-hour tour |
| Group tour | 45-minute tour; staffing depends on group size |
| Block | A tour plus its 15-minute buffer before and after (what the amby is actually scheduled for) |
| Committee lead | An ambassador who leads a committee; kept off tours "for the most part" |
| Office shifts, committee duties | What remains of an ambassador's hours after tours and desks |
| Clock-in | One continuous period of being clocked in |
| Work week | See open question Q1 (notes say "Wednesday - Thursday", likely a typo) |

## 4. Operations reference (from the supervisor's notes)

**Tours**
- Individual tours: 1 hour, start from 9:00am, last tour at 4:00pm (hourly).
- Group tours: 45 minutes at 9:30, 11:30 and 1:30.
- 2 ambassadors must be scheduled for each tour.
- Each ambassador is scheduled 15 minutes before and 15 minutes after the tour. Examples from the notes: individual tour at 9:30am means scheduled 9:15 to 10:45; group tour at 9:30am means scheduled 9:15 to 10:30.

**Front desk**
- WC shifts: 8am-11am, 11am-2pm, 2pm-5pm.
- SVC shifts: 8:30am-11:30am, 11:30am-2:30pm, 2:30pm-5:30pm.
- These times include opening and closing. Opening duties go to the ambassador on the first shift at that location (WC 8-11 opens WC; SVC 8:30-11:30 opens SVC). Closing duties go to the ambassador whose WC or SVC desk shift ends at 5.

**Check-in**
- Check-in for tours starts 1 hour before the tour (10am tour: check-in 9:00 to 9:45am).
- It can be assigned to the ambassador on the SVC front desk shift.

**Everything else**
- Each ambassador needs a minimum of 2 tours per week; remaining hours are office shifts and committee duties.
- Committee duty times are provided by each committee lead for their members. Committee leads have a weekly meeting (input from DeWayne).
- Winter break: ambassadors can work full time, 40 hours.

## 5. Rules catalog

Every scheduling rule has an ID so code, tests and discussions can reference it. "Config" names the setting in code where it lives.

| ID | Rule | Type | Source | Config / notes |
| --- | --- | --- | --- | --- |
| R1 | Exactly 2 ambassadors per tour | Hard | Notes | `AMBYS_PER_TOUR` |
| R2 | Tour blocks include 15 min before and after | Hard | Notes | `BUFFER_MIN` |
| R3 | Only schedule an ambassador inside their availability | Hard | Implied | Whole padded block must fit inside ANY ONE of that day's windows (`can_work`) |
| R4 | No more than 6 hours in a single clock-in | Hard | Notes | `MAX_CLOCKIN_HRS`. Currently enforced as a daily total, which is stricter than the real rule. See I-12 |
| R5 | No more than 20 hours per work week during the semester, 40 during winter and summer break. "CANNOT GO OVER" | Hard | Notes | `SEMESTER_WEEK_HRS`=20, `BREAK_WEEK_HRS`=40, `BREAK_PERIODS`; cap chosen by `weekly_cap_hrs(dates)`. Break dates are placeholders (Q15). Enforced across days in the solver, pre-check capacity and Backups |
| R6 | No back-to-back tours. 10am individual + 12pm individual is OK; 10am individual + 11:30 group is not. At least a 30-minute gap | Hard | Notes | `MIN_GAP_MIN`. Measured between padded blocks (see Q2) |
| R7 | Each ambassador has at least 2 tours per week | Hard, for everyone who can reach it (committee leads exempt) | Notes; hard per team answer to Q3 (supervisor to confirm) | `MIN_TOURS_PER_WEEK`=2, `LEADS_EXEMPT_FROM_MIN_TOURS`=True. Pre-check works out from availability (tour blocks, 30-minute gap rule R6, daily and weekly limits) who can fit the minimum. Those who can are required to get it. Those who cannot are exempt, get a WARNING in Problems with the reason, and are marked "needs a decision" in the Hours tab (`--strict-min-tours` stops the run instead). Supply check: tour spots vs. minimum x required people, ERROR with the shortfall if too small. Tours beyond the minimum are spread evenly (objective: leads off tours, then smallest spread in tour counts, then smallest busiest-person hours) |
| R8 | Committee leads are not put on tours "for the most part" | Soft | Notes | Penalty in objective. See Q4. With real data, a lead is a peach-highlighted name cell (loader) |
| R9 | Opener and closer duties go to first and last desk shifts of each location | Hard | Notes | Implemented as labels on desk shifts |
| R10 | Tour check-in is handled by the SVC desk ambassador | Hard | Notes | Reported per tour |
| R11 | One ambassador cannot work two overlapping shifts | Hard | Implied | Desk shifts and tour blocks cannot overlap |
| R12 | Remaining hours become office shifts and committee duties | Fill | Notes | Not yet generated. Needs committee times |
| R13 | Each desk shift has exactly 1 ambassador | Hard | Assumption A1 | See Section 6 |
| R14 | Spread hours evenly across ambassadors | Soft | Our choice | Minimizes the busiest person's hours |

## 6. Assumptions and open questions

Assumptions are what the code currently does when the notes are silent. Open questions need a human answer (supervisor unless noted). When one is answered, move it to the decision log in Section 15.

**Assumptions in the code today**

| ID | Assumption | Where |
| --- | --- | --- |
| A1 | 1 ambassador per desk shift | Desk shift `need` |
| A2 | Desk shifts and tours may sit back-to-back with no gap (the 30-min rule applies to tours only) | `conflict()` |
| A3 | Check-in runs from 60 minutes before to 15 minutes before the tour, for both individual and group tours | `CHECKIN_*` |
| A4 | A desk ambassador covering check-in is any SVC ambassador whose shift overlaps the window | Output logic |
| A5 | Committee leads may work front desk shifts | Eligibility |

**Open questions**

| ID | Question | Current default | Needed by |
| --- | --- | --- | --- |
| Q1 | The notes say the work week is "Wednesday - Thursday". Is that Wednesday through Tuesday, or something else? | The code treats the whole date range passed in as one week. With `--start` that is Monday to Saturday (the availability file has those six day columns). Calendar Monday is the assumed week start until the supervisor answers | Before real data |
| Q2 | Is the 30-minute gap measured between padded blocks or between tour times? The notes' two examples only agree with measuring between padded blocks | Between padded blocks | Before real data |
| Q4 | How strict is "committee leads off tours for the most part"? When may a lead be used? Are leads exempt from the 2-tour minimum? | Heavy penalty, not forbidden. Leads are exempt from the minimum (`LEADS_EXEMPT_FROM_MIN_TOURS`) | Before real data |
| Q5 | What happens if no valid schedule exists: stop and report, or relax a rule (which one first)? | Stop and report | Before winter |
| Q6 | For group tours, how does group size map to number of ambassadors? | Always 2 | Before winter |
| Q7 | The 9:00am tour's check-in (8:00 to 8:45) starts before SVC opens at 8:30. Who covers it? | Flagged as a NOTICE in Problems | Before real data |
| Q8 | Can one ambassador hold a tour and a desk shift on the same day? Can they hold both WC and SVC the same day? | Yes, if no overlap | Before real data |
| Q9 | Committee duty times and the committee-lead weekly meeting times (DeWayne, committee leads) | Not modeled | Committee build |
| Q10 | Winter tour dates and date range | Unknown | Winter build |
| Q12 | Does "clocked in more than 6 hours" mean consecutive hours or total hours in a day? | Total hours in a day | Before real data |
| Q13 | Does a break rule exist (meal break after N hours)? | None | Before winter |
| Q14 | Are there tour types or desk shifts that require training or certification? | No | Before real data |
| Q15 | What are the real dates of the semesters, winter break and summer break? | Placeholders in `BREAK_PERIODS`: winter 2026-12-12 to 2027-01-10, summer 2027-05-08 to 2027-08-22. **UNCONFIRMED**; anything else counts as semester (20h) | Before winter |
| Q16 | Which cap applies to a boundary week that is partly semester and partly break? | The lower cap (20h) for the whole week | Before winter |
| Q17 | Does the 6-hour single clock-in rule (R4) still apply during breaks, when people work 40 hours? | Yes, same 6h limit | Before winter |
| Q18 | Are there other work-hour limits (daily maximum, minimum rest between days, maximum days in a row, student visa or payroll rules)? | None modeled | Before winter |
| Q19 | Do tours and desk shifts run on Saturday (the availability file has a Saturday column and `--start` schedules Monday to Saturday)? Same times as weekdays? | Yes: every date passed gets the full weekday pattern | Before real data |
| Q20 | Do other cell highlight colors in the availability file (yellow, red, orange, etc.) mean anything? | Only peach means committee lead; other colors are reported as a NOTICE and ignored | Before real data |
| Q21 | What should happen with the Notes / Special Requests column and with availability text the loader had to repair or could not read? | Notes: NOTICE, not applied to the schedule. Repaired cells: used, NOTICE asks a human to confirm. Unreadable cells: treated as not available, WARNING | Before real data |
| Q22 | Is a person with no availability all week expected (on leave)? Should they appear in the Hours tab? | Kept in the roster with 0 hours, NOTICE in Problems | Before real data |
| Q23 | R7 is hard per the team. Confirm with the supervisor, and say what to do with someone whose availability cannot fit 2 tours (the 30-minute gap rule included): ask them for more availability, waive the minimum, or something else? | Exempt from the minimum, WARNING in Problems, "needs a decision" in the Hours tab. `--strict-min-tours` stops the run instead | Before real data |

## 7. Data contracts

These are proposed layouts, not final. Change them freely, but update this section. Real data files live in `data/` which is git-ignored. Fake sample files live in `samples/` and are committed.

**Availability workbook** (real layout, read by `availability_loader.py`; one `.xlsx`, first sheet, kept in `data/`). It replaces the earlier proposed `availability.csv`.

| Column (header text, case-insensitive) | Example | Notes |
| --- | --- | --- |
| Name | Jane Doe | Required, unique. A peach fill on this cell (Office theme accent 2, about 60% lighter) marks a committee lead. Other fill colors are reported, not used |
| Email | | Never read into the result |
| Monday Availability ... Saturday Availability | `[["8:00 AM", "11:00 AM"], ["2:00 PM", "8:00 PM"]]` | A JSON list of `[start, end]` windows in 12-hour text. `[]` or blank means not available. Several windows per day are allowed; touching or overlapping ones are merged. A header only needs to start with the weekday name |
| Notes / Special Requests | | Optional; any text produces a NOTICE telling a human to read it |

Data-quality handling: badly formatted cells whose time pairs can be recovered are used and reported as NOTICE; unreadable cells count as not available (WARNING); windows that end before they start are dropped (WARNING). Missing Name or weekday columns, duplicate names, or an empty file stop the run with a plain message. The loader returns `{"ambys": {name: {"lead", "windows": {iso_date: [(start_min, end_min), ...]}, "notes"}}, "issues": [{"Severity", "Item", "Issue"}]}`, and the scheduler uses the same shape for the fake roster. ERROR stops the run; WARNING and NOTICE are listed on the Problems tab only.

**tours.csv** `[BACKLOG]`, not built; tours still follow the built-in pattern

| Column | Example | Notes |
| --- | --- | --- |
| date | 2026-11-03 | |
| type | Individual or Group | |
| start | 09:30 | |
| group_size | 12 | Optional; used if Q6 is answered |

**Settings** (eventually `config.yaml`): `AMBYS_PER_TOUR`, `BUFFER_MIN`, `MIN_GAP_MIN`, `MAX_CLOCKIN_HRS`, `SEMESTER_WEEK_HRS`, `BREAK_WEEK_HRS`, `BREAK_PERIODS`, `SOLVER_TIME_LIMIT_SEC`, `MIN_TOURS_PER_WEEK`, `LEADS_EXEMPT_FROM_MIN_TOURS`, desk shift definitions, check-in window, week start day.

**Reference input:** a copy of a previous week's shift schedule exported from Teams (Tirth can export it). Use it to understand real operations and to validate the script's output. It contains real names, so keep it in `data/`.

**Output workbook** (`schedule_output.xlsx`), one file per week:

| Tab | Contents |
| --- | --- |
| Schedule | Every tour with both ambassadors, then "Can cover (free)" (available for the padded block, no overlap or 30-min-gap conflict, under daily and weekly caps) and "Also available (busy)" (available but on another shift then, swap needed), then check-in window and who covers check-in. Both lists: fewest weekly hours first, committee leads last marked "(lead)" |
| Front Desk | WC and SVC shifts with ambassador and Opens/Closes duties |
| Backups | For every tour, ambassadors who could cover it (free, available, not a lead, under cap). Group tours list everyone eligible |
| Hours | Per ambassador: tours, desk shifts, hours by type, total, weekly cap check, "Tours target met" (yes, needs a decision, or n/a (lead)) and "Reason if not" (why the person cannot reach the minimum, from the pre-check) |
| Legend | Plain-English definitions of Can cover (free), Also available (busy), (lead), and the call-out order (free, then leads, then busy). Same text in `README.md` |
| Problems | ERROR, WARNING and NOTICE rows, with plain-English explanation naming the shift and the reason. Includes one WARNING per person who cannot reach the minimum, a "Tour supply" row (NOTICE, or ERROR with the shortfall when tour spots are fewer than minimum x required people) and a "Minimum tours" summary |
| Office and Committee | `[BACKLOG]` remaining hours per ambassador |

## 8. Architecture and code layout

Today everything is in `prototype_scheduler.py` (plus `availability_loader.py` for reading the availability workbook), in this order: settings, fake inputs, shift building, eligibility, pre-check, solver model, output. That is fine while the rules are changing.

Target layout once the multi-day week works (do this refactor in one dedicated change, not piecemeal, to avoid merge conflicts):

```
ambassador-scheduler/
  PRD.md            this file
  CLAUDE.md         short pointer for agents
  README.md         how to run
  main.py           entry point
  scheduler/
    config.py       settings and shift definitions
    loader.py       read availability and tours, validate columns and values
    shifts.py       build tours and desk shifts for a date range
    precheck.py     feasibility checks and Problems rows
    model.py        OR-Tools constraints and objective
    report.py       Excel output
  samples/          fake CSVs, committed
  data/             real files, NEVER committed
  tests/            pytest rule checks
```

Design principles:
- Rules are data, not logic. Numbers live in config.
- The pre-check runs before the solver and explains problems in plain language.
- The solver must never silently relax a hard rule. Violations are reported, not hidden.
- Output must be deterministic enough to review: same inputs should give a similar schedule, and large changes should be explainable.

## 9. Roadmap and acceptance criteria

| Phase | Goal | Done when | Status |
| --- | --- | --- | --- |
| 1 | One-day prototype: tours, desks, check-in, pre-check, backups | Runs on fake data, all rule checks pass, Problems tab reports shortages | `[DONE]` |
| 2 | Multi-day week with weekly cap and 2-tour minimum | A fake full week passes all rule checks; no one over the weekly cap; every ambassador has 2+ tours or Problems explains why not | `[NEXT]` |
| 3 | Real inputs | Reads the availability workbook (done) and a tours file (not built), rejects bad data with clear messages, runs on a fall week from real data | Availability reading `[DONE]` on synthetic data; first run on the real file `[NEXT]`; tours file `[BACKLOG]` |
| 4 | Fall test | Output compared against last week's Teams schedule; supervisor reviews; fixes applied. Target: first week of November | `[BLOCKED]` on data |
| 5 | Committee and office hours | Committee times and lead meeting placed; leftover hours labeled | `[BLOCKED]` on Q9 |
| 6 | Winter deployment | Weekly cap set to 40, winter date range loaded, full-time scheduling tested | `[BLOCKED]` on Q10 |
| 7 | Usability | Replacement finder, nicer Excel, optional web page | `[BACKLOG]` |

## 10. Improvement backlog

Owner column: write a name when you start an item so two people (or agents) do not build the same thing. Priority: P1 needed for fall test, P2 needed for winter, P3 nice to have.

| ID | Item | Priority | Tag | Owner |
| --- | --- | --- | --- | --- |
| I-01 | Multi-day scheduling over a date range with weekly hour cap | P1 | `[DONE]` | GitHub Copilot |
| I-02 | Minimum 2 tours per week per ambassador: hard rule for everyone who can reach it (pre-check, supply check, `--strict-min-tours`); Hours tab shows target met and reason; Problems tab summarizes. Supervisor still to confirm (Q23) | P1 | `[DONE]` as a hard rule | vhugo23 with Claude Code |
| I-03 | Read availability workbook and tours file with validation and friendly errors. Progress: loader and `--availability`/`--start` wiring done on synthetic data; to do: run on the real file and review its issues, tours file | P1 | `[NEXT]` | vhugo23 with Claude Code |
| I-04 | Parse the Teams schedule export to compare script output with last week | P1 | `[BACKLOG]` | |
| I-05 | Problems tab improvements: name the cause (for example, "only Ava and Ben free at 3:45pm") and suggest a fix | P1 | `[BACKLOG]` | |
| I-06 | pytest suite that checks every rule R1 to R14 on generated schedules | P1 | `[BACKLOG]` | |
| I-07 | Move settings to config.yaml; week start day and caps configurable | P1 | `[BACKLOG]` | |
| I-08 | Hours tab: weekly total, cap check, tour count vs minimum, conditional coloring | P1 | `[BACKLOG]` | |
| I-09 | Committee duties and the committee-lead weekly meeting | P2 | `[BLOCKED]` | |
| I-10 | Leftover hours generated as office shifts and committee time | P2 | `[BLOCKED]` | |
| I-11 | Winter mode: 40-hour weeks, full-time patterns, break rules | P2 | `[BLOCKED]` | |
| I-12 | Real "single clock-in" rule: limit continuous work, not daily total (see Q12, Q13) | P2 | `[BACKLOG]` | |
| I-13 | Group tour staffing from group size (see Q6) | P2 | `[BLOCKED]` | |
| I-14 | Replacement finder: when someone calls out, list ranked replacements and optionally re-solve with all other assignments locked | P2 | `[IDEA]` | |
| I-15 | Manual overrides: a file of locked assignments the solver must keep | P2 | `[IDEA]` | |
| I-16 | Fairness across weeks: remember past weeks so tours, openers and closers rotate evenly | P3 | `[IDEA]` | |
| I-17 | Ambassador preferences (preferred shifts, days off) as soft rules | P3 | `[IDEA]` | |
| I-18 | Qualifications (trained for opening, specific tour types, languages) if Q14 says they exist | P3 | `[IDEA]` | |
| I-19 | Schedule diff: show what changed from last week or after a re-run | P3 | `[IDEA]` | |
| I-20 | Explanations: "why is Ava on this tour?" report | P3 | `[IDEA]` | |
| I-21 | Formatted Excel (color by shift type, print-ready), plus PDF or Word export | P3 | `[IDEA]` | |
| I-22 | Simple web page (Streamlit) with upload and Generate button for non-coders | P3 | `[IDEA]` | |
| I-23 | Microsoft Forms for collecting availability in a consistent format | P3 | `[IDEA]` | |
| I-24 | Calendar or Teams export of the final schedule (ICS files) | P3 | `[IDEA]` | |
| I-25 | What-if mode: compare caps (20 vs 40) or removing an ambassador | P3 | `[IDEA]` | |
| I-26 | Package as a double-click app for non-technical staff | P3 | `[IDEA]` | |

## 11. Testing strategy

- **Rule tests (pytest):** after generating a schedule from sample data, assert every hard rule: 2 ambassadors per tour, no overlaps, gap rule, caps, availability, minimum tours, leads on tours only when flagged.
- **Failure tests:** feed deliberately broken data (a tour nobody can cover, a cap too low, a missing column) and assert the Problems tab explains it instead of crashing.
- **Regression sample:** keep 2 or 3 fake weeks in `samples/` that always pass.
- **Real-data check (fall test):** compare against last week's Teams schedule; a human reviews every Problems row.
- **Edge cases to include:** only one ambassador available at a time slot, all leads available, an ambassador with a 2-hour window, a week with fewer tours than usual, a full 40-hour winter week.

## 12. Working agreements

**For everyone (humans and agents)**
- Read this PRD first. Do not change a rule without updating Sections 5, 6 or 15.
- Never commit real names, availability, Teams exports or any file from `data/`. Use fake data in `samples/`.
- Keep the repo private.
- Commit small, with a message that says what changed. Run the script and the tests before committing.

**Parallel work protocol** (this team works in parallel and across several AI agents)
- Before starting: `git pull`, then claim an item by writing your name in the Owner column of Section 10 and pushing that change.
- Work on a branch per item: `git switch -c i-01-multiday`. Merge back through a pull request, and have another person or agent review it.
- Only one person edits a given area at a time. Until the Section 8 refactor happens, `prototype_scheduler.py` is a single shared file, so keep changes small and merge often. Do not reformat or reorganize it.
- Do not run the big refactor in parallel with feature work. Do it once, on its own, when Phase 2 is merged.
- Agents: before finishing, state which rule IDs you touched and update Section 2 status.

**Agent-specific**
- Keep settings as named constants or config, never buried numbers.
- When a rule is ambiguous, pick the safer reading, write it as an assumption in Section 6, and tell the user.
- Prefer clear Problems-tab messages over silent behavior.
- Never relax a hard rule to make a schedule fit. Report the conflict.

## 13. Privacy and security

- Ambassador names, availability and schedules are personal information. Keep them out of Git, screenshots and chat prompts shared outside the team. Use fake data when asking an AI tool for help.
- No passwords, API keys or tokens in the repo. If one is ever needed, use a `.env` file and keep it in `.gitignore`.
- Do not share login credentials between teammates. Each person uses their own accounts.

## 14. Risks

| Risk | Effect | Mitigation |
| --- | --- | --- |
| Availability arrives late or in an inconsistent format | Delays fall test | Fake samples now; strict loader with clear errors; Microsoft Forms later |
| Rules conflict when few ambassadors are available | No valid schedule | Pre-check and Problems tab; decide Q5 relaxation order with supervisor |
| Open questions answered differently than assumed | Rework | Keep assumptions as config; decide Q1 to Q4 early |
| Parallel edits collide in one file | Lost work | Section 12 protocol; refactor once |
| Real data leaks into GitHub | Privacy issue | `.gitignore`, private repo, `samples/` for fake data only |
| Winter dates unknown | Delays winter config | Date-range driven design; winter mode only changes config |

## 15. Decision log and changelog

**Decisions**

| Date | Decision | By |
| --- | --- | --- |
| 2026-10-23 | Use Python with OR-Tools CP-SAT, pandas, openpyxl | Team |
| 2026-10-23 | Gap rule R6 measured between padded blocks, because it matches both examples in the notes (pending Q2) | Team, provisional |
| 2026-10-23 | Repo is private; real data stays out of Git | Team |
| 2026-10-23 | **Q3 answered by the team:** the 2-tour minimum (R7) is a HARD rule, to be confirmed with the supervisor (Q23). Whoever cannot reach it from their availability is exempt, flagged, and left for a human to decide; leads are exempt (Q4 stays open) | Team, provisional |
| 2026-10-23 | Any availability window ending at exactly 5:00 PM is extended to 5:30 PM, by default (`LATE_END_FROM`, `LATE_END_TO`; `--no-late-extension` turns it off). Team decision, to be confirmed with the supervisor. Affects R3 (availability) and R9 (closers need to reach the 5:30 PM SVC close). Problems tab gets one NOTICE with the number of windows changed | Team |
| 2026-10-23 | Availability arrives as an Excel workbook (one row per person, one column per weekday, JSON-like window lists, peach name = committee lead), not CSV. Answers Q11 | Team |

**Changelog**

| Date | Change |
| --- | --- |
| 2026-10-23 | Phase 1 shipped: one-day tours, desks, check-in, pre-check, Problems tab, backups. Repo created on GitHub |
| 2026-10-23 | I-01 shipped: prototype now schedules across a multi-day date range and enforces the weekly cap in the same solver model |
| 2026-10-23 | R5 now period-based: 20h semester, 40h break, chosen from the schedule dates (placeholder dates, Q15). Backups cap check fixed (same-day hours vs 6h, week hours vs weekly cap), pre-check capacity respects the weekly cap, pytest tests added |
| 2026-10-23 | Tests: hard-rule checker (R1, R3, R5, R6, R8, R11, R13), Backups test, 4-day cap 17 (solves) and 16 (pre-check ERROR; fake week needs 198h vs 192h capacity). `weekly_cap_hrs` validates its input. Solver time limit is now `SOLVER_TIME_LIMIT_SEC`. `.vscode/` git-ignored |
| 2026-10-23 | Schedule tab gains "Can cover (free)" and "Also available (busy)" columns; leads included and marked (this shows leads as options, the Backups tab still excludes them; see Q4) |
| 2026-10-23 | Legend tab added to the workbook and README created with the same definitions |
| 2026-10-23 | I-03 progress: `availability_loader.py` wired into the scheduler. New options `--availability` and `--start` (a Monday; schedules Monday to Saturday). Availability is now a list of windows per day (fake roster converted); R3 `can_work` accepts a block that fits inside any one window; pre-check capacity sums windows capped by the daily and weekly limits; lead flag comes from the peach highlight; loader issues go to the Problems tab (only ERROR stops the run). Rules touched: R3, R5 (pre-check capacity), R8 (lead source). Tests: end-to-end synthetic workbook, peach leads off tours, CLI validation. `*.xlsx` and `~$*` git-ignored, README data/ note |
| 2026-10-23 | Late extension (5:00 to 5:30 PM) added as default behavior, with one counted NOTICE and `--no-late-extension`. Added `--days N` (default 6), short console output (ERROR rows in full, counts for WARNING and NOTICE) and a neighboring-shift availability hint on each pre-check ERROR. Rules touched: R3, R9 |
| 2026-10-23 | I-02 shipped as a goal (R7, Q3 open): objective is now leads off tours, then most non-leads at `MIN_TOURS_PER_WEEK`, then smallest spread in tours, then smallest busiest-person hours. Only tour availability counts. Hours tab gains "Tours target met" and "Reason if not"; Problems gains "Tour supply" and "Minimum tours" rows. Rules touched: R7, R8, R14 |
| 2026-10-23 | I-02 is now a hard rule (R7): pre-check finds who cannot fit 2 tours (WARNING with reason, exempt, "needs a decision" in Hours), solver requires the minimum for everyone else, supply check stops with an ERROR stating the shortfall, `--strict-min-tours` stops the run when anyone cannot reach it, leads exempt via `LEADS_EXEMPT_FROM_MIN_TOURS`. Objective keeps the spread and busiest-hours terms; the "most people reach the minimum" term is gone. Tests in `tests/test_min_tours.py`; the solver-limit fixture in `tests/conftest.py` is now session-scoped so the module fixture also gets the 5s limit (a 30s setup before). Rules touched: R7, R6 (in the pre-check), R8 |
| 2026-10-23 | Master PRD created |

## 16. People and contacts

| Who | Role |
| --- | --- |
| Supervisor | Owns requirements; answers open questions (name to be added) |
| Tirth | Exports last week's shift schedule from Teams |
| DeWayne | Input on committee-lead weekly meeting |
| Committee leads | Provide committee duty times for their members |
| Project team (3 people) | Build, test and deploy; owners assigned in Section 10 |
