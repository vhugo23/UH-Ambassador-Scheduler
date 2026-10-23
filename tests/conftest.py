import pytest

import prototype_scheduler as ps


@pytest.fixture(autouse=True)
def short_solver_limit(monkeypatch):
    monkeypatch.setattr(ps, "SOLVER_TIME_LIMIT_SEC", 5)
