"""Scheduler wired to availability_loader. Synthetic workbooks only, no real data."""
import pytest
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.styles.colors import Color

import availability_loader as al
import prototype_scheduler as ps
from test_multiday_week import check_hard_rules

MON = "2026-11-02"
HEADERS = ["Name", "Email", "Monday Availability", "Tuesday Availability", "Wednesday Availability",
           "Thursday Availability", "Friday Availability", "Saturday Availability", "Notes / Special Requests"]
FULL_DAY = '[["8:00 AM", "6:00 PM"]]'
LEADS = {"Lead 1", "Lead 2", "Lead 3"}


def peach():
    return PatternFill(fill_type="solid", fgColor=Color(theme=5, tint=0.5999938962981048))


def make_workbook(tmp_path, n_regular=20, extra_rows=()):
    """n_regular free-all-week ambassadors, 3 peach leads (also free all week), plus extra_rows
    ([name, [6 cells], notes])."""
    wb = Workbook()
    ws = wb.active
    ws.append(HEADERS)
    rows = [(f"Amby {i:02d}", [FULL_DAY] * 6, None) for i in range(1, n_regular + 1)]
    rows += [(name, [FULL_DAY] * 6, None) for name in sorted(LEADS)]
    rows += list(extra_rows)
    for name, cells, notes in rows:
        ws.append([name, "fake@example.edu"] + cells + [notes])
        if name in LEADS:
            ws.cell(ws.max_row, 1).fill = peach()
    path = tmp_path / "availability.xlsx"
    wb.save(path)
    return path


def load_and_solve(path, dates):
    loaded = al.load_availability(path, dates)
    result = ps.solve_schedule_for_dates(dates, loaded["ambys"], loaded["issues"])
    return loaded, result


def test_end_to_end_week_from_workbook(tmp_path):
    split_day = '[["8:00 AM", "10:00 AM"], ["1:00 PM", "6:00 PM"]]'  # two windows in one day
    path = make_workbook(tmp_path, extra_rows=[
        ("Split Windows", [split_day] * 6, "Please read me"),
    ])
    dates = al.week_dates(MON)[:3]

    loaded, result = load_and_solve(path, dates)

    check_hard_rules(dates, result, loaded["ambys"])
    assert len(result[0]) == 11 * len(dates)
    problems = result[4]
    assert (problems["Item"] == "Split Windows").any(), "loader NOTICE rows should reach the Problems tab"
    assert "ERROR" not in problems["Severity"].values


def test_main_runs_from_command_line(tmp_path, monkeypatch):
    from openpyxl import load_workbook

    path = make_workbook(tmp_path, n_regular=30)
    ps.main(["--availability", str(path), "--start", MON])

    book = load_workbook(ps.OUTPUT_FILE)
    tours = list(book["Schedule"].iter_rows(min_row=2, values_only=True))
    assert len(tours) == 11 * 6  # Monday to Saturday
    assert {r[0] for r in tours} == set(al.week_dates(MON))
    assert not LEADS & ({r[4] for r in tours} | {r[5] for r in tours})


def test_peach_ambassadors_are_not_put_on_tours(tmp_path):
    path = make_workbook(tmp_path)
    dates = al.week_dates(MON)[:3]

    loaded, result = load_and_solve(path, dates)

    assert {n for n, a in loaded["ambys"].items() if a["lead"]} == LEADS
    on_tours = {r["Amby 1"] for r in result[0]} | {r["Amby 2"] for r in result[0]}
    assert not LEADS & on_tours
    desk_ambys = {r["Amby"] for r in result[2]}
    assert desk_ambys  # sanity: desks are still staffed
    hours = result[3].set_index("Amby")
    assert hours.loc[sorted(LEADS), "Tours"].sum() == 0


def test_can_work_needs_one_window_to_hold_the_whole_block():
    ambys = {"Split": {"lead": False, "windows": {"d": [(8 * 60, 10 * 60), (13 * 60, 17 * 60 + 30)]}}}
    shift = lambda block: {"date": "d", "block": block}
    assert ps.can_work("Split", shift((8 * 60 + 15, 9 * 60 + 45)), ambys)
    assert ps.can_work("Split", shift((13 * 60 + 45, 15 * 60 + 15)), ambys)
    assert not ps.can_work("Split", shift((9 * 60 + 15, 10 * 60 + 30)), ambys)   # runs past the first window
    assert not ps.can_work("Split", shift((12 * 60 + 45, 14 * 60 + 15)), ambys)  # starts before the second
    assert not ps.can_work("Split", shift((10 * 60 + 30, 12 * 60)), ambys)       # in the gap
    assert not ps.can_work("Split", {"date": "other", "block": (8 * 60 + 15, 9 * 60)}, ambys)


def test_precheck_sums_windows_and_caps_them():
    # One ambassador, windows totalling 5h on Monday: capacity is 5h, not the 9.5h span.
    ambys = {"Split": {"lead": False, "windows": {"2026-11-02": [(8 * 60, 10 * 60), (14 * 60, 17 * 60)]}}}
    with pytest.raises(SystemExit):
        ps.solve_schedule_for_dates(["2026-11-02"], ambys)


def test_warnings_do_not_stop_the_run_but_errors_do(tmp_path, capsys):
    path = make_workbook(tmp_path, extra_rows=[("Texty", ["Open after 10AM"] + [FULL_DAY] * 5, None)])
    dates = al.week_dates(MON)[:3]
    loaded, result = load_and_solve(path, dates)
    sev = set(result[4]["Severity"])
    assert "WARNING" in sev and "ERROR" not in sev

    with pytest.raises(SystemExit):
        ps.solve_schedule_for_dates(dates, loaded["ambys"], [{"Severity": "ERROR", "Item": "x", "Issue": "boom"}])
    assert "boom" in capsys.readouterr().out


@pytest.mark.parametrize("argv,message", [
    (["--start", "2026-11-03"], "must be a Monday"),
    (["--start", "11/02/2026"], "YYYY-MM-DD"),
    (["--availability", "x.xlsx"], "needs --start"),
])
def test_bad_command_line_is_rejected(argv, message, capsys):
    with pytest.raises(SystemExit):
        ps.main(argv)
    assert message in capsys.readouterr().err


def test_unreadable_availability_file_stops_cleanly(tmp_path):
    with pytest.raises(SystemExit, match="Cannot use the availability file"):
        ps.main(["--availability", str(tmp_path / "missing.xlsx"), "--start", MON])


# ---------- late extension (team decision: windows ending 5:00 PM run to 5:30 PM) ----------
CLOSING_BLOCK = (14 * 60 + 30, 17 * 60 + 30)  # SVC closing desk shift 2:30-5:30pm


def one_window(end_min, n=1):
    return {f"P{i}": {"lead": False, "windows": {"d": [(8 * 60, end_min)], "e": [(8 * 60, 17 * 60)]}} for i in range(n)}


def test_window_ending_at_five_can_take_a_five_thirty_shift():
    ambys, changed = ps.extend_late_windows(one_window(17 * 60))
    shift = {"date": "d", "block": CLOSING_BLOCK}
    assert not ps.can_work("P0", shift, one_window(17 * 60))  # before the extension
    assert ps.can_work("P0", shift, ambys)
    assert ambys["P0"]["windows"]["d"] == [(8 * 60, 17 * 60 + 30)]


def test_window_ending_at_four_thirty_cannot():
    ambys, changed = ps.extend_late_windows(one_window(16 * 60 + 30))
    assert ambys["P0"]["windows"]["d"] == [(8 * 60, 16 * 60 + 30)]  # day "d" untouched
    assert not ps.can_work("P0", {"date": "d", "block": CLOSING_BLOCK}, ambys)


def test_extension_count_and_notice(tmp_path):
    ambys, changed = ps.extend_late_windows(one_window(17 * 60, n=3))
    assert changed == 6  # 3 people x 2 days, each window ends at 5:00 PM
    notice = ps.late_extension_notice(changed)
    assert notice["Severity"] == "NOTICE" and "6 availability windows" in notice["Issue"]


def test_extension_merges_with_a_window_starting_at_five_thirty():
    ambys = {"A": {"lead": False, "windows": {"d": [(8 * 60, 17 * 60), (17 * 60 + 30, 19 * 60)]}}}
    assert ps.extend_late_windows(ambys)[0]["A"]["windows"]["d"] == [(8 * 60, 19 * 60)]


def workbook_ending_at_five(tmp_path):
    end_five = '[["8:00 AM", "5:00 PM"]]'
    wb = Workbook()
    ws = wb.active
    ws.append(HEADERS)
    for i in range(10):  # small enough that 2 tours each fit the tour spots of a 1-day week (R7 is hard)
        ws.append([f"Amby {i:02d}", "fake@example.edu"] + [end_five] * 6 + [None])
    path = tmp_path / "availability.xlsx"
    wb.save(path)
    return path


def problems_sheet(path):
    from openpyxl import load_workbook
    return list(load_workbook(path)["Problems"].iter_rows(min_row=2, values_only=True))


def test_main_applies_extension_by_default_and_flag_turns_it_off(tmp_path):
    path = workbook_ending_at_five(tmp_path)
    args = ["--availability", str(path), "--start", MON, "--days", "1"]

    ps.main(args)  # Monday only; 10 windows end at 5:00 PM
    rows = problems_sheet(ps.OUTPUT_FILE)
    notices = [r for r in rows if r[0] == "NOTICE" and "Late extension" in r[2]]
    assert len(notices) == 1 and "10 availability windows" in notices[0][2]

    with pytest.raises(SystemExit) as e:  # without it nobody can close at 5:30, so the pre-check stops
        ps.main(args + ["--no-late-extension"])
    assert "Pre-check found errors" in str(e.value)
    rows = problems_sheet(ps.OUTPUT_FILE)
    assert not [r for r in rows if r[2] and "Late extension" in r[2]]
    assert any(r[0] == "ERROR" and "Neighboring shifts" in r[2] for r in rows)


def test_days_option_and_console_summary(tmp_path, capsys):
    path = workbook_ending_at_five(tmp_path)
    ps.main(["--availability", str(path), "--start", MON, "--days", "2"])
    out = capsys.readouterr().out
    assert "2026-11-02 to 2026-11-03" in out
    assert " NOTICE" in out and "Late extension" not in out  # counts only, not the rows
    assert len(out.splitlines()) < 8


def test_bad_days_value_is_rejected(capsys):
    with pytest.raises(SystemExit):
        ps.main(["--days", "9"])
    assert "between 1 and 7" in capsys.readouterr().err
