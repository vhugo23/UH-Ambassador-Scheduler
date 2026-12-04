# UH Ambassador Scheduler

The scheduler builds a recurring Monday–Friday schedule for campus tours and the WC and SVC front desks. It uses ambassador availability to assign shifts and creates an Excel workbook for the scheduling lead to review.

## Temporary three-ambassador version

Use `prototype_scheduler_12_3_ambys_per_tour.py` to schedule **three ambassadors per individual or group tour**. Each front desk shift still has one ambassador. The weekly target is still two tour assignments per non-lead ambassador, when availability and scheduling limits allow.

## Run the scheduler

Use Python 3.8 or later. No additional packages are required. Open a terminal in the project folder and run:

```bash
python3 prototype_scheduler_12_3_ambys_per_tour.py availability.csv
```

On Windows, use `py` if `python3` is unavailable. You can pass a CSV or an Excel workbook, such as `Winter_Availability.xlsx`, as the availability file. The default output is `winter_schedule_3_ambys_per_tour.xlsx`, written next to that input file. Use `--output` to specify a different output path.

## Prepare the inputs

- **Availability** — Use one row per ambassador, a `Name` column, and weekday columns such as `Monday` or `Monday Availability`. Enter each day's available time ranges with AM or PM, for example `[["8:00 AM", "12:00 PM"], ["2:00 PM", "5:00 PM"]]`. Leave the cell blank if the person is unavailable. Mark committee leads with `Yes` in the optional `Lead` column. The script also recognizes leads listed in `LEAD_NAMES`.
- **Tour times** — Version 12 uses its built-in tour times by default. To use your current recurring schedule, supply a CSV with `Day`, `Tour`, `Start`, and optional `Duration` columns. Use weekday names, `Individual` or `Group`, a start time such as `9:30 AM`, and a duration in minutes.

```bash
python3 prototype_scheduler_12_3_ambys_per_tour.py availability.csv --tours tours.csv
```

The script uses a fixed Monday–Friday reference week and currently applies the 20-hour semester cap. The output filename does not select break dates or activate the 40-hour break cap.

## Review the workbook

| Sheets | What to check |
| --- | --- |
| Daily Tours | Three assignment columns, tour blocks, backup options, and SVC check-in coverage. `UNFILLED` marks an open seat. |
| Daily Front Desk | WC and SVC assignments, including opening and closing duties. |
| Backups | Free replacements, available ambassadors who are already booked, and partial availability for manual review. |
| Hours | Assigned hours and whether each non-lead ambassador reached the two-tour target. |
| Problems and Legend | Staffing shortages, input issues, and explanations of workbook fields. |

Review open seats, check-in coverage, and flagged assignments before publishing the schedule.
