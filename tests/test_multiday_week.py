import pytest

import prototype_scheduler as ps

SEMESTER_WEEK = [f"2026-11-{day:02d}" for day in range(2, 7)]  # Mon-Fri, fall semester
WINTER_WEEK = [f"2026-12-{day:02d}" for day in range(14, 19)]  # Mon-Fri, winter break


def check_hard_rules(dates, result, ambys=None):
    """Assert a solved schedule obeys the hard rules, independent of the solver's own code."""
    sched_rows, backup_rows, desk_rows, hours, problems = result
    ambys = ambys or ps.build_ambys_for_dates(dates)
    shifts = ps.build_shifts_for_dates(dates)
    by_name = {s["name"]: s for s in shifts}
    desk_by_key = {(s["date"], s["loc"], ps.span(s["start"], s["end"])): s for s in shifts if s["kind"] == "Desk"}

    assigned = {a: [] for a in ambys}  # amby -> shifts
    tour_rows = {r["Tour"]: r for r in sched_rows}
    assert set(tour_rows) == {n for n, s in by_name.items() if s["kind"] == "Tour"}
    for name, row in tour_rows.items():
        pair = [row["Amby 1"], row["Amby 2"]]
        assert len(set(pair)) == 2, f"{name} needs 2 different ambys, got {pair}"  # R1
        for a in pair:
            assert not ambys[a]["lead"], f"lead {a} is on {name}"  # R8
            assigned[a].append(by_name[name])
    assert len(desk_rows) == sum(1 for s in shifts if s["kind"] == "Desk")
    for row in desk_rows:
        assigned[row["Amby"]].append(desk_by_key[row["Date"], row["Location"], row["Shift"]])  # R13

    cap = ps.weekly_cap_hrs(dates) * 60
    for a, mine in assigned.items():
        for s in mine:
            assert ps.can_work(a, s, ambys), f"{a} outside availability for {s['name']}"  # R3
        for i, s1 in enumerate(mine):
            for s2 in mine[i + 1 :]:
                if s1["date"] != s2["date"]:
                    continue
                gap = max(s2["block"][0] - s1["block"][1], s1["block"][0] - s2["block"][1])
                assert gap >= 0, f"{a} overlaps on {s1['name']} and {s2['name']}"  # R11
                if s1["kind"] == s2["kind"] == "Tour":
                    assert gap >= 30, f"{a} has a {gap}-min gap between {s1['name']} and {s2['name']}"  # R6
        assert sum(ps.mins(s) for s in mine) <= cap, f"{a} is over the weekly cap"  # R5
    assert "ERROR" not in problems["Severity"].values


@pytest.fixture(scope="module")
def three_day_result():
    return ps.solve_schedule_for_dates(SEMESTER_WEEK[:3])


def test_period_picks_cap_from_dates():
    assert ps.weekly_cap_hrs(SEMESTER_WEEK) == 20
    assert ps.weekly_cap_hrs(WINTER_WEEK) == 40
    # A week straddling two periods gets the lower cap (PRD Q16).
    assert ps.weekly_cap_hrs(["2026-12-11", "2026-12-14"]) == 20


def test_weekly_cap_rejects_empty_dates():
    with pytest.raises(ValueError, match="at least one date"):
        ps.weekly_cap_hrs([])


def test_weekly_cap_rejects_more_than_seven_dates():
    dates = [f"2026-11-{day:02d}" for day in range(2, 10)]
    with pytest.raises(ValueError, match="at most 7 dates"):
        ps.weekly_cap_hrs(dates)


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


def test_three_day_week_respects_weekly_cap(three_day_result):
    hours = three_day_result[3]

    assert (hours["Total hrs"] <= 20).all()
    assert hours["Weekly cap check"].all()
    check_hard_rules(SEMESTER_WEEK[:3], three_day_result)


def test_backups_exclude_assigned_and_leads(three_day_result):
    sched_rows, backup_rows, *_ = three_day_result
    ambys = ps.build_ambys_for_dates(SEMESTER_WEEK[:3])
    on_tour = {r["Tour"]: {r["Amby 1"], r["Amby 2"]} for r in sched_rows}

    col = "Could cover (free, available, not a lead)"
    lists = {r["Tour"]: [a for a in r[col].split(", ") if a] for r in backup_rows}
    assert any(lists.values())
    for tour, backups in lists.items():
        for a in backups:
            assert a not in on_tour[tour], f"{a} is a backup for {tour} but already on it"
            assert not ambys[a]["lead"], f"lead {a} listed as backup for {tour}"


def test_schedule_tab_cover_columns(three_day_result):
    sched_rows = three_day_result[0]
    ambys = ps.build_ambys_for_dates(SEMESTER_WEEK[:3])

    assert any(r["Can cover (free)"] for r in sched_rows)
    assert any(r["Also available (busy)"] for r in sched_rows)
    for r in sched_rows:
        lists = {}
        for col in ("Can cover (free)", "Also available (busy)"):
            entries = [e for e in r[col].split(", ") if e]
            names = [e.removesuffix(" (lead)") for e in entries]
            assert not {r["Amby 1"], r["Amby 2"]} & set(names)
            for e, n in zip(entries, names):  # marked iff lead, leads listed last
                assert e.endswith(" (lead)") == ambys[n]["lead"]
            flags = [ambys[n]["lead"] for n in names]
            assert flags == sorted(flags)
            lists[col] = set(names)
        assert not lists["Can cover (free)"] & lists["Also available (busy)"]


def test_workbook_has_legend_tab(three_day_result):
    from openpyxl import load_workbook

    ps.main()
    sheet = load_workbook(ps.OUTPUT_FILE)["Legend"]
    terms = [row[0] for row in sheet.iter_rows(min_row=2, values_only=True)]
    assert {"Can cover (free)", "Also available (busy)", "(lead)"} <= set(terms)


def test_four_day_week_cap_17_solves(monkeypatch):
    monkeypatch.setattr(ps, "SEMESTER_WEEK_HRS", 17)
    dates = SEMESTER_WEEK[:4]

    result = ps.solve_schedule_for_dates(dates)

    assert result[3]["Total hrs"].max() <= 17
    check_hard_rules(dates, result)


def test_four_day_week_cap_16_reports_error(monkeypatch, capsys):
    monkeypatch.setattr(ps, "SEMESTER_WEEK_HRS", 16)

    with pytest.raises(SystemExit, match="Pre-check found errors"):
        ps.solve_schedule_for_dates(SEMESTER_WEEK[:4])

    out = capsys.readouterr().out
    assert "ERROR" in out
    assert "weekly cap 16h" in out


def test_winter_break_40_hour_five_day_week():
    result = ps.solve_schedule_for_dates(WINTER_WEEK)
    sched_rows, _, _, hours, _ = result

    assert len(sched_rows) == 11 * len(WINTER_WEEK)
    assert (hours["Total hrs"] <= 40).all()
    assert (hours["Total hrs"] > 20).any()  # the 40h cap is actually used
    assert hours["Weekly cap check"].all()
    check_hard_rules(WINTER_WEEK, result)
