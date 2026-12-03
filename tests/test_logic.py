import sys
from pathlib import Path
import numpy as np
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
import plan as P, extensions as E

def test_round_qty():
    assert P.round_qty(204 - 0.5, 12, 0) == 204
    assert P.round_qty(10, 12, 500) == 504

def test_forecast_uses_only_past():
    y = np.arange(100, dtype=float); z = y.copy(); z[60:] = 999
    for m in E.METHODS:
        assert np.allclose(E.forecasts(y, m)[:61], E.forecasts(z, m)[:61])

def test_simulation_without_shortage():
    y = np.full(365, 10.0)
    r = E.simulate(y, y, 0.0, L=5, Q=100, z=1.645)
    assert r["served"] == r["demand"] and r["short_days"] == 0

def test_budget_respected():
    R = P.results(); o = E.optimize(E.budget_options(R), 40000)
    assert o.cost.sum() <= 40000 + 1e-6 and o.sku.is_unique

def test_base_plan_unchanged():
    R = P.results()
    assert len(R["plan"]) == 18 and round(R["plan"].order_value.sum()) == 117680
