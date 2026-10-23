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
