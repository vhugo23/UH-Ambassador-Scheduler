import pytest

import prototype_scheduler as ps

SEMESTER_WEEK = [f"2026-11-{day:02d}" for day in range(2, 7)]  # Mon-Fri, fall semester
WINTER_WEEK = [f"2026-12-{day:02d}" for day in range(14, 19)]  # Mon-Fri, winter break


def test_period_picks_cap_from_dates():
    assert ps.weekly_cap_hrs(SEMESTER_WEEK) == 20
    assert ps.weekly_cap_hrs(WINTER_WEEK) == 40
    # A week straddling two periods gets the lower cap (PRD Q16).
    assert ps.weekly_cap_hrs(["2026-12-11", "2026-12-14"]) == 20


def test_five_day_week_cap_binds():
    """A 5-day fall week needs more hours than 12 ambys can give at 20h each."""
    with pytest.raises(SystemExit, match="Pre-check found errors"):
        ps.solve_schedule_for_dates(SEMESTER_WEEK)


def test_cap_too_low_reports_clear_problem(monkeypatch, capsys):
    monkeypatch.setattr(ps, "SEMESTER_WEEK_HRS", 10)

    with pytest.raises(SystemExit):
        ps.solve_schedule_for_dates(SEMESTER_WEEK)

    out = capsys.readouterr().out
    assert "ERROR" in out
    assert "Overall staffing" in out
    assert "weekly cap 10h" in out


def test_three_day_week_respects_weekly_cap():
    _, _, _, hours, problems = ps.solve_schedule_for_dates(SEMESTER_WEEK[:3])

    assert (hours["Total hrs"] <= 20).all()
    assert hours["Weekly cap check"].all()
    assert "ERROR" not in problems["Severity"].values


def test_winter_break_40_hour_five_day_week():
    sched_rows, _, _, hours, problems = ps.solve_schedule_for_dates(WINTER_WEEK)

    assert len(sched_rows) == 11 * len(WINTER_WEEK)
    assert "ERROR" not in problems["Severity"].values
    assert (hours["Total hrs"] <= 40).all()
    assert (hours["Total hrs"] > 20).any()  # the 40h cap is actually used
    assert hours["Weekly cap check"].all()
