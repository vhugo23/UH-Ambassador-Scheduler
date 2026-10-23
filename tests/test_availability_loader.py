"""
Tests for availability_loader.py. Uses a tiny fake workbook built on the fly,
so no real ambassador data is needed or stored in the repo.
"""
import pytest
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.styles.colors import Color

import availability_loader as al

HEADERS = ["Name", "Email", "Monday Availability", "Tuesday Availability", "Wednesday Availability",
           "Thursday Availability", "Friday Availability", "Saturday Availability", "Notes / Special Requests"]
MON = "2026-11-02"  # a Monday
FAKE_EMAIL = "fake.person@example.edu"


def peach():
    return PatternFill(fill_type="solid", fgColor=Color(theme=5, tint=0.5999938962981048))


def yellow():
    return PatternFill(fill_type="solid", fgColor="FFFFFF00")


def make_book(tmp_path, people, headers=None):
    """people: list of dicts with name, optional cells (list of 6 raw values), notes, fill."""
    wb = Workbook()
    ws = wb.active
    ws.append(headers or HEADERS)
    for p in people:
        cells = p.get("cells", ['[]'] * 6)
        ws.append([p["name"], FAKE_EMAIL] + cells + [p.get("notes")])
        if p.get("fill"):
            ws.cell(ws.max_row, 1).fill = p["fill"]
    path = tmp_path / "avail.xlsx"
    wb.save(path)
    return path


def one(path, dates=None):
    return al.load_availability(path, dates or al.week_dates(MON))


# ---------- time parsing ----------
def test_parse_time_handles_noon_and_midnight():
    assert al.parse_time("8:00 AM") == 480
    assert al.parse_time("12:00 PM") == 720
    assert al.parse_time("12:30 AM") == 30
    assert al.parse_time("5:00 PM") == 1020
    with pytest.raises(ValueError):
        al.parse_time("noon")


def test_week_dates_is_monday_to_saturday():
    assert al.week_dates(MON) == ["2026-11-02", "2026-11-03", "2026-11-04",
                                  "2026-11-05", "2026-11-06", "2026-11-07"]


# ---------- reading availability ----------
def test_windows_map_to_the_right_weekday(tmp_path):
    cells = ['[["8:00 AM", "1:00 PM"]]', '[]', '[["10:00 AM", "5:00 PM"]]', '[]', '[["9:00 AM", "4:00 PM"]]', None]
    path = make_book(tmp_path, [{"name": "Test One", "cells": cells}])
    w = one(path)["ambys"]["Test One"]["windows"]
    assert w["2026-11-02"] == [(480, 780)]
    assert w["2026-11-03"] == []
    assert w["2026-11-04"] == [(600, 1020)]
    assert w["2026-11-06"] == [(540, 960)]
    assert w["2026-11-07"] == []  # blank cell


def test_adjacent_and_overlapping_windows_are_merged(tmp_path):
    cells = ['[["8:00 AM", "11:00 AM"], ["11:00 AM", "2:00 PM"], ["1:00 PM", "3:00 PM"]]'] + ['[]'] * 5
    path = make_book(tmp_path, [{"name": "Test Two", "cells": cells}])
    assert one(path)["ambys"]["Test Two"]["windows"][MON] == [(480, 900)]


def test_two_separate_windows_stay_separate(tmp_path):
    cells = ['[["8:00 AM", "10:00 AM"], ["1:00 PM", "3:00 PM"]]'] + ['[]'] * 5
    path = make_book(tmp_path, [{"name": "Test Three", "cells": cells}])
    assert one(path)["ambys"]["Test Three"]["windows"][MON] == [(480, 600), (780, 900)]


# ---------- committee leads and highlights ----------
def test_peach_name_is_a_lead_and_other_colors_are_not(tmp_path):
    path = make_book(tmp_path, [
        {"name": "Lead Person", "fill": peach()},
        {"name": "Yellow Person", "fill": yellow()},
        {"name": "Plain Person"},
    ])
    result = one(path)
    assert result["ambys"]["Lead Person"]["lead"] is True
    assert result["ambys"]["Yellow Person"]["lead"] is False
    assert result["ambys"]["Plain Person"]["lead"] is False
    notices = [i for i in result["issues"] if i["Item"] == "Yellow Person" and "yellow" in i["Issue"]]
    assert notices, "a non-peach highlight should be reported so a human can say what it means"


# ---------- messy cells ----------
@pytest.mark.parametrize("raw,expected", [
    ('[[["8:00 AM", "11:00 AM"],["2:00 PM", "8:00 PM"]]', [(480, 660), (840, 1200)]),  # extra bracket
    ('[["1:00 PM", 5:00 PM"]]', [(780, 1020)]),                                          # missing quote
    ('["2:30 PM", "5:00 PM"]', [(870, 1020)]),                                           # not nested
    ('["4:00 PM", "5:00 PM"]]', [(960, 1020)]),                                          # stray bracket
])
def test_malformed_cells_are_repaired_and_flagged(tmp_path, raw, expected):
    path = make_book(tmp_path, [{"name": "Messy", "cells": [raw] + ['[]'] * 5}])
    result = one(path)
    assert result["ambys"]["Messy"]["windows"][MON] == expected
    assert any(i["Severity"] == "NOTICE" and "badly formatted" in i["Issue"] for i in result["issues"])


def test_free_text_is_not_guessed(tmp_path):
    cells = ['[]'] * 5 + ["Open after 10AM"]
    path = make_book(tmp_path, [{"name": "Texty", "cells": cells}])
    result = one(path)
    assert result["ambys"]["Texty"]["windows"]["2026-11-07"] == []
    assert any(i["Severity"] == "WARNING" and "could not be read" in i["Issue"] for i in result["issues"])


def test_window_that_ends_before_it_starts_is_dropped_with_warning(tmp_path):
    cells = ['[["11:30 PM", "1:00 PM"], ["8:30 AM", "10:00 AM"]]'] + ['[]'] * 5
    path = make_book(tmp_path, [{"name": "Typo", "cells": cells}])
    result = one(path)
    assert result["ambys"]["Typo"]["windows"][MON] == [(510, 600)]
    assert any(i["Severity"] == "WARNING" and "ends before it starts" in i["Issue"] for i in result["issues"])


def test_notes_and_empty_weeks_are_flagged(tmp_path):
    path = make_book(tmp_path, [{"name": "Noted", "notes": "Please read me"}])
    issues = [i["Issue"] for i in one(path)["issues"]]
    assert any("note or special request" in t for t in issues)
    assert any("No availability" in t for t in issues)


# ---------- privacy and fatal errors ----------
def test_emails_are_never_returned(tmp_path):
    path = make_book(tmp_path, [{"name": "Private Person", "cells": ['[["8:00 AM", "9:00 AM"]]'] + ['[]'] * 5}])
    assert FAKE_EMAIL not in repr(one(path))


def test_duplicate_names_are_rejected(tmp_path):
    path = make_book(tmp_path, [{"name": "Same Name"}, {"name": "Same Name"}])
    with pytest.raises(al.AvailabilityFileError, match="twice"):
        one(path)


def test_missing_name_column_is_rejected(tmp_path):
    path = make_book(tmp_path, [{"name": "Whoever"}], headers=["Person"] + HEADERS[1:])
    with pytest.raises(al.AvailabilityFileError, match="Name"):
        one(path)


def test_missing_weekday_column_is_rejected(tmp_path):
    headers = [h for h in HEADERS if not h.startswith("Tuesday")]
    path = make_book(tmp_path, [{"name": "Whoever", "cells": ['[]'] * 5}], headers=headers)
    with pytest.raises(al.AvailabilityFileError, match="Tuesday"):
        one(path)


def test_empty_file_is_rejected(tmp_path):
    path = make_book(tmp_path, [])
    with pytest.raises(al.AvailabilityFileError, match="No ambassadors"):
        one(path)


@pytest.mark.parametrize("bad_dates", [[], al.week_dates(MON, days=7) + ["2026-11-09"]])
def test_date_list_must_be_one_week(tmp_path, bad_dates):
    path = make_book(tmp_path, [{"name": "Whoever"}])
    with pytest.raises(ValueError):
        al.load_availability(path, bad_dates)
