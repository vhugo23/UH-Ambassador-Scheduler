import pytest

import prototype_scheduler as ps


@pytest.fixture(autouse=True)
def short_solver_limit(monkeypatch, tmp_path):
    monkeypatch.setattr(ps, "SOLVER_TIME_LIMIT_SEC", 5)
    monkeypatch.setattr(ps, "OUTPUT_FILE", str(tmp_path / "schedule_output.xlsx"))
