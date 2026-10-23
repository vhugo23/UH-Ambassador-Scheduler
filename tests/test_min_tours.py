"""I-02 / R7: the minimum tours per week is a HARD rule for everyone who can reach it. Synthetic rosters only."""
import pytest

import availability_loader as al
import prototype_scheduler as ps
from test_multiday_week import check_hard_rules

MON = "2026-11-02"
DATES = al.week_dates(MON)[:3]
FULL_DAY = [(8 * 60, 17 * 60 + 30)]


def roster(n_regular, n_leads=1, extra=None, dates=None):
    dates = dates or DATES
    people = {f"Amby {i:02d}": {"lead": False, "windows": {d: FULL_DAY for d in dates}} for i in range(n_regular)}
    people.update({f"Lead {i}": {"lead": True, "windows": {d: FULL_DAY for d in dates}} for i in range(n_leads)})
    people.update(extra or {})
    return dates, people


def hours_by_name(result):
    return result[3].set_index("Amby")


def problem(result, item):
    return result[4][result[4]["Item"] == item].iloc[0]


# Three people who cannot reach 2 tours, each for a different reason.
CANNOT_REACH = {
    # Free only 6:00-7:30am, before any tour or desk shift.
    "Early Bird": {"lead": False, "windows": {d: [(6 * 60, 7 * 60 + 30)] for d in DATES}},
    # Only the 9:00 individual tour on Monday fits (block 8:45-10:15).
    "One Tour": {"lead": False, "windows": {DATES[0]: [(8 * 60 + 45, 10 * 60 + 15)]}},
    # Three tours fit (9:00, 9:30 group, 10:00) but all overlap each other, so no two can be worked.
    "Too Close": {"lead": False, "windows": {DATES[0]: [(8 * 60 + 45, 11 * 60 + 15)]}},
}


def test_everyone_can_reach_two_so_everyone_gets_at_least_two():
    dates, ambys = roster(12)
    result = ps.solve_schedule_for_dates(dates, ambys)
    check_hard_rules(dates, result, ambys)
    hours = hours_by_name(result)
    regular = hours[~hours["Lead"]]
    assert (regular["Tours target met"] == "yes").all()
    assert (regular["Tours"] >= ps.MIN_TOURS_PER_WEEK).all()
    assert regular["Tours"].max() - regular["Tours"].min() <= 1  # 66 spots over 12 people: the spread objective evens it out
    assert hours.loc["Lead 0", "Tours"] == 0 and hours.loc["Lead 0", "Tours target met"] == "n/a (lead)"
    assert problem(result, "Minimum tours")["Severity"] == "NOTICE"
    assert problem(result, "Tour supply")["Severity"] == "NOTICE"
    assert "WARNING" not in result[4]["Severity"].values


def test_people_who_cannot_reach_are_exempt_flagged_and_the_others_still_meet_it():
    dates, ambys = roster(12, extra=CANNOT_REACH)
    result = ps.solve_schedule_for_dates(dates, ambys)
    check_hard_rules(dates, result, ambys)
    hours = hours_by_name(result)
    for name, reason in {"Early Bird": "No availability during any tour time",
                         "One Tour": "only 1 tour",
                         "Too Close": "no 2 of them can be worked together"}.items():
        assert hours.loc[name, "Tours target met"] == "needs a decision"
        assert reason in hours.loc[name, "Reason if not"]
        warning = problem(result, name)
        assert warning["Severity"] == "WARNING" and reason in warning["Issue"] and "Exempt" in warning["Issue"]
    assert "30 minutes apart" in problem(result, "Too Close")["Issue"]  # the gap rule is named
    others = hours.loc[[f"Amby {i:02d}" for i in range(12)]]
    assert (others["Tours target met"] == "yes").all() and (others["Tours"] >= ps.MIN_TOURS_PER_WEEK).all()
    summary = problem(result, "Minimum tours")
    assert summary["Severity"] == "WARNING" and "3 cannot reach it" in summary["Issue"]
    assert "12 ambassadors must each have 2 tours" in problem(result, "Tour supply")["Issue"]  # exempt people not counted


def test_too_few_tour_spots_stops_with_an_error_that_says_by_how_much(capsys):
    dates, ambys = roster(14, dates=[MON])  # 22 spots, but 14 people x 2 = 28 needed
    with pytest.raises(SystemExit, match="Pre-check found errors"):
        ps.solve_schedule_for_dates(dates, ambys)
    out = capsys.readouterr().out
    assert "Not enough tours for the minimum" in out
    assert "22 tour spots" in out and "needs 28 spots" in out and "Short by 6 spots" in out


def test_strict_min_tours_stops_the_run_when_someone_cannot_reach_it(capsys):
    dates, ambys = roster(12, extra=CANNOT_REACH)
    with pytest.raises(SystemExit, match="Pre-check found errors"):
        ps.solve_schedule_for_dates(dates, ambys, strict_min_tours=True)
    out = capsys.readouterr().out
    assert "ERROR" in out and "Early Bird" in out and "--strict-min-tours is on" in out
    # Everyone can reach it: strict changes nothing.
    dates, ambys = roster(12)
    result = ps.solve_schedule_for_dates(dates, ambys, strict_min_tours=True)
    check_hard_rules(dates, result, ambys)


def test_strict_min_tours_command_line_flag():
    assert ps.parse_args(["--strict-min-tours"]).strict_min_tours is True
    assert ps.parse_args([]).strict_min_tours is False


def test_leads_are_exempt_by_default_and_the_setting_turns_that_off(monkeypatch):
    early = {"lead": True, "windows": {d: [(6 * 60, 7 * 60 + 30)] for d in DATES}}
    dates, ambys = roster(12, n_leads=0, extra={"Early Lead": early})

    result = ps.solve_schedule_for_dates(dates, ambys)
    check_hard_rules(dates, result, ambys)
    assert hours_by_name(result).loc["Early Lead", "Tours target met"] == "n/a (lead)"
    assert not (result[4]["Item"] == "Early Lead").any()

    monkeypatch.setattr(ps, "LEADS_EXEMPT_FROM_MIN_TOURS", False)
    result = ps.solve_schedule_for_dates(dates, ambys)
    assert hours_by_name(result).loc["Early Lead", "Tours target met"] == "needs a decision"
    assert problem(result, "Early Lead")["Severity"] == "WARNING"


def test_gap_rule_is_part_of_reaching_the_minimum():
    tours = [s for s in ps.build_shifts_for_dates([MON]) if s["kind"] == "Tour"]
    by_name = {s["name"]: s for s in tours}
    nine, eleven, ten = (by_name[f"{MON} Individual {t}"] for t in ("9:00am", "11:00am", "10:00am"))
    assert ps.min_tours_blocker([nine, eleven], 20) is None  # padded blocks 8:45-10:15 and 10:45-12:15: exactly 30 apart
    assert "no 2 of them can be worked together" in ps.min_tours_blocker([nine, ten], 20)
