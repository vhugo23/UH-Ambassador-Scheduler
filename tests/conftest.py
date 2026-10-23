import pytest

import prototype_scheduler as ps


@pytest.fixture(scope="session", autouse=True)
def short_solver_limit():
    """Session scope on purpose: a module-scoped fixture (three_day_result) is built before any function-scoped
    autouse fixture runs, so a function-scoped patch would never apply to it and it solved with the full limit."""
    mp = pytest.MonkeyPatch()
    mp.setattr(ps, "SOLVER_TIME_LIMIT_SEC", 5)
    yield
    mp.undo()


@pytest.fixture(autouse=True)
def temp_output_file(monkeypatch, tmp_path):
    monkeypatch.setattr(ps, "OUTPUT_FILE", str(tmp_path / "schedule_output.xlsx"))
