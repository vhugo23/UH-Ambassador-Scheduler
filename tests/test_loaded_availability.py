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
