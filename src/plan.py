"""Excel -> pandas -> SQLite (SQL) -> розрахунок плану дозамовлення."""
import sqlite3
from pathlib import Path
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
INPUT = ROOT / "input" / "inventory_planning_data.xlsx"
Z, H, S, PLAN_DATE = 1.645, 0.25, 75.0, pd.Timestamp("2026-01-01")


def load_db():
    x = pd.read_excel(INPUT, sheet_name=None)
    con = sqlite3.connect(":memory:")
    d = x["Daily_Demand"].assign(date=lambda t: t.date.dt.strftime("%Y-%m-%d"))
    po = x["Open_POs"].assign(expected_date=lambda t: t.expected_date.dt.strftime("%Y-%m-%d"))
    for name, df in [("sku_raw", x["SKU_Master"]), ("demand_raw", d), ("onhand_raw", x["On_Hand"]),
                     ("po_raw", po), ("breaks_raw", x["Price_Breaks"])]:
        df.to_sql(name, con, index=False)
    con.executescript((ROOT / "sql" / "01_clean.sql").read_text(encoding="utf-8"))
    return con


def q(con, name):
    return pd.read_sql((ROOT / "sql" / name).read_text(encoding="utf-8"), con)


def round_qty(qty, case, moq):
    """До цілого ящика і не менше мінімального замовлення."""
    return int(np.ceil(max(qty, moq) / case - 1e-9) * case)


def price_at(tiers, qty):
    return tiers[tiers.min_qty_units <= qty].sort_values("min_qty_units").unit_cost_usd.iloc[-1]


def build(con, sku_override=None):
    sku = pd.read_sql("SELECT * FROM sku", con)
    for (code, col), value in (sku_override or {}).items():
        sku.loc[sku.sku == code, col] = value
    sku = sku[sku.status == "Active"].set_index("sku")
    matrix = q(con, "02_demand_matrix.sql").pivot(index="sku", columns="date", values="units")
    t = sku.join(pd.read_sql("SELECT * FROM onhand_raw", con).set_index("sku"))
    po = pd.read_sql("SELECT * FROM po_raw", con, parse_dates=["expected_date"])
    t["open_po"] = po.groupby("sku").quantity_units.sum().reindex(t.index).fillna(0)
    t["annual"] = matrix.sum(axis=1)
    t["mean_d"] = matrix.mean(axis=1)
    t["std_d"] = matrix.std(axis=1, ddof=1)
    t["value"] = t.annual * t.unit_cost_usd
    order = t.value.sort_values(ascending=False)
    cum = order.cumsum() / order.sum()
    t["abc"] = pd.Series(np.where(cum <= .80, "A", np.where(cum <= .95, "B", "C")), index=order.index)
    t["ss"] = Z * t.std_d * np.sqrt(t.lead_time_days)
    t["rop"] = t.mean_d * t.lead_time_days + t.ss
    t["eoq"] = np.sqrt(2 * t.annual * S / (H * t.unit_cost_usd))
    t["order_qty"] = [round_qty(r.eoq, r.case_pack, r.min_order_qty_units) for r in t.itertuples()]
    t["position"] = t.on_hand_units + t.open_po
    t["reorder"] = t.position <= t.rop
    t["still_below_rop"] = t.reorder & (t.position + t.order_qty <= t.rop)
    # Ризик: прогноз залишку по днях до приходу нового замовлення (середній попит + відкриті PO)
    first = []
    for code, r in t.iterrows():
        stock, day_out = r.on_hand_units, None
        for day in range(int(r.lead_time_days)):
            date = PLAN_DATE + pd.Timedelta(days=day)
            stock += po[(po.sku == code) & (po.expected_date == date)].quantity_units.sum()
            stock -= r.mean_d
            if stock < 0:
                day_out = date
                break
        first.append(day_out)
    t["stockout_date"] = first
    return t, matrix, po


def price_breaks(con, t):
    b = pd.read_sql("SELECT * FROM breaks_raw", con)
    rows = []
    for code, r in t[t.supplier_id == "S03"].iterrows():
        tiers = b[b.sku == code].sort_values("min_qty_units").reset_index(drop=True)
        cands = {r.order_qty}
        for i, tier in tiers.iterrows():
            top = tiers.min_qty_units.iloc[i + 1] - 1 if i + 1 < len(tiers) else np.inf
            eoq = np.sqrt(2 * r.annual * S / (H * tier.unit_cost_usd))
            cands.add(round_qty(min(max(eoq, tier.min_qty_units), top), r.case_pack, r.min_order_qty_units))
            cands.add(round_qty(tier.min_qty_units, r.case_pack, r.min_order_qty_units))
        for qty in sorted(c for c in cands if c > 0):
            c = price_at(tiers, qty)
            tc = r.annual * c + r.annual / qty * S + qty / 2 * H * c
            rows.append((code, int(qty), c, tc, qty == r.order_qty))
    cand = pd.DataFrame(rows, columns=["sku", "qty", "unit_price", "total_cost", "is_base_eoq"])
    best = cand.loc[cand.groupby("sku").total_cost.idxmin()].set_index("sku")
    base = cand[cand.is_base_eoq].set_index("sku")
    best["base_qty"] = base.qty
    # За умовою: порівняння з EOQ за базовою ціною
    r = t.loc[best.index]
    best["base_cost"] = (r.annual * r.unit_cost_usd + r.annual / best.base_qty * S
                         + best.base_qty / 2 * H * r.unit_cost_usd)
    best["saving"] = best.base_cost - best.total_cost
    # Реалістично: якщо EOQ/MOQ уже дає знижку, постачальник її застосує й так
    best["saving_vs_current"] = base.total_cost - best.total_cost
    return cand, best


def scenario(t, extra_days=7):
    s = t[t.supplier_id == "S03"].copy()
    s["ss_new"] = Z * s.std_d * np.sqrt(s.lead_time_days + extra_days)
    s["extra_ss_value"] = (s.ss_new - s.ss) * s.unit_cost_usd
    s["rop_new"] = s.mean_d * (s.lead_time_days + extra_days) + s.ss_new
    s["newly_triggered"] = (s.position <= s.rop_new) & ~s.reorder
    return s


def results():
    con = load_db()
    t, matrix, po = build(con)
    cand, best = price_breaks(con, t)
    sc = scenario(t)
    plan = t[t.reorder].assign(order_value=lambda p: p.order_qty * p.unit_cost_usd)
    return dict(con=con, t=t, matrix=matrix, po=po, cand=cand, best=best, sc=sc, plan=plan)
