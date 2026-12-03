"""Розширення понад оригінальне завдання: бектест, прогнозування, бюджет."""
import numpy as np
import pandas as pd
from scipy.optimize import milp, LinearConstraint, Bounds
from scipy.stats import norm
import plan as P

TRAIN, VALID_START = 273, 181          # дні: тест з 1 жовтня; вибір моделі на липні–вересні
METHODS = {"mean": None, "ma28": 28, "ma56": 56, "ses05": 0.05, "ses15": 0.15}
NAMES = {"mean": "Середнє за всю історію (оновлюється)", "ma28": "Ковзне середнє, 28 днів",
         "ma56": "Ковзне середнє, 56 днів", "ses05": "Експоненційне згладжування, α=0.05",
         "ses15": "Експоненційне згладжування, α=0.15"}


def forecasts(y, method):
    """f[t] = прогноз денного попиту на день t лише за даними до t-1."""
    s = pd.Series(y, dtype=float)
    if method == "mean":
        f = s.expanding().mean()
    elif method.startswith("ma"):
        f = s.rolling(METHODS[method], min_periods=1).mean()
    else:
        f = s.ewm(alpha=METHODS[method], adjust=False).mean()
    f = f.shift(1)
    f.iloc[0] = s.iloc[0]
    return f.to_numpy()


def lead_time_errors(y, f, L, start, end):
    """Помилки прогнозу попиту за термін поставки; вікно не виходить за end."""
    return np.array([y[t:t + L].sum() - f[t] * L for t in range(start, end - L + 1)])


def simulate(y, level, sigma, L, Q, z, start=TRAIN):
    """Щоденна симуляція: незадоволений попит втрачається. level[t] — прогноз на день t."""
    ss = z * sigma * np.sqrt(L)
    stock = float(np.ceil(ss + Q))          # припущення: стартовий запас SS + одна партія
    pipeline, served, short_days, inv, orders, cycles, bad = {}, 0.0, 0, [], 0, 0, 0
    received = 0.0
    initial = stock
    for t in range(start, len(y)):
        arrived = pipeline.pop(t, [])
        for qty, had_short in arrived:
            stock += qty; received += qty; cycles += 1; bad += had_short[0]
        sold = min(stock, y[t]); stock -= sold; served += sold
        if sold < y[t]:
            short_days += 1
            for items in pipeline.values():
                for _, flag in items: flag[0] = 1
        inv.append(stock)
        position = stock + sum(q for items in pipeline.values() for q, _ in items)
        rop = level[t] * L + ss
        if position <= rop:
            lots = int(np.floor((rop - position) / Q)) + 1
            pipeline.setdefault(t + L, []).append((lots * Q, [0])); orders += 1
    assert abs(initial + received - served - stock) < 1e-6   # баланс запасу
    return dict(demand=float(y[start:].sum()), served=served, short_days=short_days,
                avg_stock=float(np.mean(inv)), orders=orders, cycles=cycles, cycles_short=bad)


def prepare(R):
    t, matrix = R["t"], R["matrix"]
    items = []
    for code, r in t.iterrows():
        y = matrix.loc[code].to_numpy(float)
        D = y[:TRAIN].mean() * 365
        Q = P.round_qty(np.sqrt(2 * D * P.S / (P.H * r.unit_cost_usd)), r.case_pack, r.min_order_qty_units)
        L = int(r.lead_time_days)
        f = {m: forecasts(y, m) for m in METHODS}
        # вибір методу для SKU тільки за липень–вересень
        scores = {m: np.abs(lead_time_errors(y, f[m], L, VALID_START, TRAIN)).mean() for m in METHODS}
        items.append(dict(sku=code, y=y, L=L, Q=Q, cost=r.unit_cost_usd, f=f, best=min(scores, key=scores.get)))
    return items


def policy(item, name):
    y, L = item["y"], item["L"]
    if name == "task":                       # правило із завдання: параметри за січень–вересень
        return np.full(len(y), y[:TRAIN].mean()), y[:TRAIN].std(ddof=1)
    m = item["best"] if name == "selected" else name
    f = item["f"][m]
    return f, (y[28:TRAIN] - f[28:TRAIN]).std(ddof=1)


def run_policy(items, name, z=P.Z):
    rows = []
    for it in items:
        level, sigma = policy(it, name)
        res = simulate(it["y"], level, sigma, it["L"], it["Q"], z)
        rows.append(dict(sku=it["sku"], cost=it["cost"], **res))
    return pd.DataFrame(rows).set_index("sku")


def metrics(df):
    return dict(fill_rate=df.served.sum() / df.demand.sum(), cycle_service=1 - df.cycles_short.sum() / df.cycles.sum(),
                sku_with_stockout=int((df.short_days > 0).sum()), short_days=int(df.short_days.sum()),
                lost_value=float(((df.demand - df.served) * df.cost).sum()),
                avg_inventory=float((df.avg_stock * df.cost).sum()), orders=int(df.orders.sum()))


def accuracy(items):
    rows = []
    for name in ["task"] + list(METHODS) + ["selected"]:
        err = actual = bias = 0.0
        for it in items:
            level, _ = policy(it, name)
            e = lead_time_errors(it["y"], level, it["L"], TRAIN, len(it["y"]))
            a = sum(it["y"][t:t + it["L"]].sum() for t in range(TRAIN, len(it["y"]) - it["L"] + 1))
            err += np.abs(e).sum() * it["cost"]; bias -= e.sum() * it["cost"]; actual += a * it["cost"]
        rows.append(dict(method=name, wape=err / actual, bias=bias / actual))
    return pd.DataFrame(rows).set_index("method")


def shortage(position, mean, sd):
    """Очікуваний дефіцит за нормального розподілу попиту."""
    if sd <= 0:
        return max(mean - position, 0.0)
    k = (position - mean) / sd
    return sd * (norm.pdf(k) - k * (1 - norm.cdf(k)))


def budget_options(R, review=30):
    rows = []
    for code, r in R["t"].iterrows():
        H = r.lead_time_days + review
        mean, sd = r.mean_d * H, r.std_d * np.sqrt(H)
        base = shortage(r.position, mean, sd)
        quantities = {P.round_qty(k * r.eoq, r.case_pack, r.min_order_qty_units) for k in (0.5, 1, 1.5, 2, 3, 4, 6)}
        for q in sorted(quantities):
            gain = (base - shortage(r.position + q, mean, sd)) * r.unit_cost_usd
            if gain >= 1:
                rows.append(dict(sku=code, qty=q, unit_cost=r.unit_cost_usd, cost=q * r.unit_cost_usd, protected=gain))
    return pd.DataFrame(rows)


def optimize(opt, budget):
    """Цілочисельна оптимізація: не більше одного варіанта на SKU, сума в межах бюджету."""
    onehot = pd.get_dummies(opt.sku).to_numpy(float).T
    res = milp(-opt.protected.to_numpy(), integrality=np.ones(len(opt)), bounds=Bounds(0, 1),
               constraints=[LinearConstraint(opt.cost.to_numpy()[None, :], ub=budget), LinearConstraint(onehot, ub=1)],
               options={"time_limit": 60, "mip_rel_gap": 1e-4})
    assert res.x is not None, res.message
    return opt[res.x > 0.5]


def priority_rule(R, budget):
    """Просте правило з меморандуму: EOQ за пріоритетом (дефіцит, клас, дата), поки вистачає грошей."""
    p = R["plan"].assign(risk=R["plan"].stockout_date.notna())
    p = p.sort_values(["risk", "abc", "stockout_date"], ascending=[False, True, True])
    left, chosen = budget, []
    for code, r in p.iterrows():
        if r.order_value <= left:
            chosen.append((code, r.order_qty)); left -= r.order_value
    return chosen


def value_of(R, chosen, review=30):
    total = spent = 0.0
    for code, q in chosen:
        r = R["t"].loc[code]; H = r.lead_time_days + review
        mean, sd = r.mean_d * H, r.std_d * np.sqrt(H)
        total += (shortage(r.position, mean, sd) - shortage(r.position + q, mean, sd)) * r.unit_cost_usd
        spent += q * r.unit_cost_usd
    return total, spent


def run(R):
    items = prepare(R)
    names = ["task"] + list(METHODS) + ["selected"]
    sims = {n: run_policy(items, n) for n in names}
    summary = pd.DataFrame({n: metrics(d) for n, d in sims.items()}).T
    acc = accuracy(items)
    curve = pd.DataFrame([dict(policy=n, z=z, **metrics(run_policy(items, n, z)))
                          for n in ["task", "ma56", "selected"] for z in (0.5, 1.0, 1.28, 1.645, 2.05, 2.33, 3.0)])
    opt = budget_options(R)
    budgets = [30000, 58840, 90000, 117681, 150000, 250000]
    rows, picks = [], {}
    for b in budgets:
        o = optimize(opt, b); picks[b] = o
        rule_value, rule_spent = value_of(R, priority_rule(R, b))
        rows.append(dict(budget=b, rule_spent=rule_spent, rule_protected=rule_value,
                         opt_spent=o.cost.sum(), opt_protected=o.protected.sum(), opt_sku=len(o)))
    chosen_methods = pd.Series([i["best"] for i in items]).value_counts()
    return dict(items=items, sims=sims, summary=summary, acc=acc, curve=curve, budget=pd.DataFrame(rows),
                picks=picks, chosen=chosen_methods)
