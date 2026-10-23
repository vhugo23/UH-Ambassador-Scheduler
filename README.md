# UH Ambassador Scheduler

Builds a weekly schedule for tours, front desks and check-in, and writes it to `schedule_output.xlsx`.

Run: `python prototype_scheduler.py` (needs `pip install ortools pandas openpyxl`). Close the workbook in Excel first, or the file cannot be saved.

Rules and plans live in `PRD.md`. The data in the script is fake.

## Reading the Schedule tab

Each tour shows the two people working it (Amby 1 and Amby 2), then two lists of other people. The same text is on the Legend tab in the workbook.

- **Can cover (free):** people who are available for the whole tour, including the 15 minutes before and after, and are not working anything else around that time. Adding this tour would not push them over their daily or weekly hour limit.
- **Also available (busy):** people who are available for that time but are already working another shift then. They could only take the tour if someone covers their other shift (a swap).
- **(lead):** the person is a committee lead. Leads are kept off tours when possible, so they are listed last in each group.
- **Order of names:** in each list, the people with the fewest hours that week come first.

### When someone calls out

1. Ask the people in **Can cover (free)**, from the first name down.
2. If nobody can, ask the leads in that list.
3. If still nobody, look at **Also available (busy)** and arrange a swap.

## Real data goes in `data/`

Put real availability workbooks in the `data/` folder. It is git-ignored, so names and availability are never committed. `*.xlsx` files are ignored everywhere in the repo as well. Use fake files in `samples/` for anything that gets shared or committed.

Run on a real file (the start date is a Monday; the schedule covers Monday to Saturday):

`python prototype_scheduler.py --availability "data/<file>.xlsx" --start 2026-11-02`

Without options the script uses the built-in fake roster. To preview how the availability file is read, without scheduling: `python availability_loader.py "data/<file>.xlsx" 2026-11-02`.

### Options

- `--days N`: number of days from `--start`, 1 to 7 (default 6, Monday to Saturday).
- `--strict-min-tours`: see "Minimum tours per person" below.
- `--no-late-extension`: by default, any availability window that ends at exactly 5:00 PM is extended to 5:30 PM (team decision, to be confirmed with the supervisor). This lets people close the SVC desk, which ends at 5:30 PM. The Problems tab says how many windows were changed. Use this option to turn it off.

The console shows ERROR rows in full and only counts for WARNING and NOTICE; the Problems tab in the workbook has everything. Each pre-check ERROR for an understaffed shift also says how many people are available for the shifts just before and after it.

### Minimum tours per person

Every non-lead ambassador must have at least 2 tours per week (`MIN_TOURS_PER_WEEK`). This is a required rule (the team's answer to PRD Q3, to be confirmed with the supervisor). Committee leads are exempt (`LEADS_EXEMPT_FROM_MIN_TOURS`).

- **Before solving**, the script checks each person's availability for 2 tours that fit together (tour plus 15 minutes before and after, at least 30 minutes between tours, within the daily and weekly hour limits). Anyone who cannot gets a WARNING on the Problems tab that says why. They are exempt from the minimum and the **Hours** tab marks them "needs a decision".
- **The solver** then requires the minimum for everyone else. Tours beyond the minimum are spread as evenly as possible, then total hours are evened out. Committee leads stay off tours.
- **Tour supply:** the script compares the tour spots with 2 x the number of people who must reach the minimum. If there are too few spots it stops with an ERROR that says by how many.
- `--strict-min-tours`: stop the run, instead of exempting people, when anyone cannot reach the minimum.

The **Hours** tab has "Tours target met" (yes, needs a decision, or n/a (lead)) and "Reason if not". The **Problems** tab has one row per person who cannot reach the minimum, the tour supply, and a summary.
