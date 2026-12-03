"""Графіки та зображення SQL-запитів і аркушів Excel для звіту."""
import html
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright
import plan as P
import extensions as E

F = P.ROOT / "output" / "fig"; F.mkdir(parents=True, exist_ok=True)
R = P.results(); t, matrix, best, con = R["t"], R["matrix"], R["best"], R["con"]

def save(name):
    plt.tight_layout(); plt.savefig(F / name, dpi=170); plt.close()

# Графіки
m = matrix.sum(); m.index = pd.to_datetime(m.index); m = m.resample("MS").sum() / 1000
plt.figure(figsize=(8, 3)); plt.bar([d.strftime("%m") for d in m.index], m.values, color="#3157d5")
plt.title("Попит за місяцями 2025, тис. шт."); save("demand.png")
v = t.value.sort_values(ascending=False).cumsum() / t.value.sum() * 100
plt.figure(figsize=(8, 3.2)); plt.plot(range(1, len(v) + 1), v.values, color="#3157d5")
for y in (80, 95): plt.axhline(y, ls="--", color="#b83b3b", lw=1)
plt.xlabel("Кількість SKU"); plt.ylabel("Накопичена частка вартості, %"); plt.title("ABC-аналіз"); save("abc.png")
top = best.saving.sort_values(ascending=False).head(8)[::-1] / 1000
plt.figure(figsize=(8, 3.2)); plt.barh(top.index, top.values, color="#237a45")
plt.title("Найбільша річна економія від знижок S03, тис. $"); save("breaks.png")

X = E.run(R)
plt.figure(figsize=(8, 3.6))
for n, label, col in [("task", "Правило завдання", "#8a93a3"), ("ma56", "Ковзне середнє 56 днів", "#237a45"), ("selected", "Вибір методу для SKU", "#3157d5")]:
    c = X["curve"][X["curve"].policy == n]
    plt.plot(c.avg_inventory / 1000, c.fill_rate * 100, "o-", label=label, color=col)
plt.xlabel("Середній запас, тис. $"); plt.ylabel("Виконаний попит, %"); plt.title("Запас і рівень виконання попиту, жовтень–грудень"); plt.legend(); plt.grid(alpha=.3); save("tradeoff.png")
bb = X["budget"]
plt.figure(figsize=(8, 3.4))
plt.plot(bb.budget / 1000, bb.opt_protected / 1000, "o-", label="Оптимізація", color="#3157d5")
plt.plot(bb.budget / 1000, bb.rule_protected / 1000, "o-", label="Просте правило (план EOQ)", color="#8a93a3")
plt.xlabel("Бюджет, тис. $"); plt.ylabel("Захищений попит, тис. $"); plt.title("Що дає кожен рівень бюджету"); plt.legend(); plt.grid(alpha=.3); save("budget.png")

CSS = """<style>body{margin:0;background:#fff;font:14px Arial}.box{display:inline-block;padding:8px;min-width:760px}
pre{background:#1e2430;color:#e6e9ef;padding:14px;margin:0;font:13px 'DejaVu Sans Mono',monospace;white-space:pre-wrap;max-width:900px}
.bar{background:#d9dee7;padding:6px 12px;font-weight:bold}table{border-collapse:collapse;width:100%}
td,th{border:1px solid #c9ced6;padding:4px 9px;white-space:nowrap;text-align:left}th{background:#eef0f4;font-weight:normal;color:#444}
.h td{background:#d9e1f2;font-weight:bold}.in{color:#00f;background:#ff0}</style>"""

def table(df):
    head = "".join(f"<th>{html.escape(str(c))}</th>" for c in df.columns)
    body = "".join("<tr>" + "".join(f"<td>{html.escape(str(v))}</td>" for v in r) + "</tr>" for r in df.itertuples(index=False))
    return f"<table><tr>{head}</tr>{body}</table>"

def sql_view(file, result, note):
    code = (P.ROOT / "sql" / file).read_text(encoding="utf-8")
    return f"<div class=bar>sql/{file}</div><pre>{html.escape(code)}</pre><div class=bar>{note}</div>{table(result)}"

demand = pd.read_sql("SELECT * FROM demand_day ORDER BY sku, date LIMIT 6", con)
calendar = P.q(con, "02_demand_matrix.sql")
abc = P.q(con, "03_abc.sql").head(8)
abc["annual_value"] = abc.annual_value.map("${:,.0f}".format); abc["cum_share"] = abc.cum_share.map("{:.1%}".format)
views = {
    "sql1": sql_view("01_clean.sql", demand, "Результат: demand_day (перші 6 рядків)"),
    "sql2": sql_view("02_demand_matrix.sql", calendar.head(8), f"Результат: {len(calendar):,} рядків (перші 8)"),
    "sql3": sql_view("03_abc.sql", abc, "Результат (8 найдорожчих за споживанням)"),
    "sql4": sql_view("04_data_checks.sql", P.q(con, "04_data_checks.sql"), "Результат перевірки даних"),
}

split = P.q(con, "05_train_test.sql")
views["sql5"] = sql_view("05_train_test.sql", split.head(8), f"Результат: {len(split)} рядків (перші 8)")

path = P.ROOT / "output" / "reorder_plan.xlsx"
values, formulas = load_workbook(path, data_only=True), load_workbook(path)

def show(v, fmt):
    if v is None: return ""
    if hasattr(v, "strftime"): return v.strftime("%d.%m.%Y")
    if isinstance(v, str): return v
    if "%" in fmt: return f"{v:.1%}"
    if "$" in fmt: return f"${v:,.2f}" if ".00" in fmt else f"${v:,.0f}"
    if ".000" in fmt: return f"{v:.3f}"
    if ".00" in fmt: return f"{v:,.2f}"
    if "." in fmt: return f"{v:.3f}"
    return f"{v:,.0f}"

def excel_view(sheet, rows, cols):
    ws = values[sheet]
    letters = "".join(f"<th>{chr(64 + c)}</th>" for c in cols)
    out = f"<div class=bar>reorder_plan.xlsx — аркуш {sheet}</div><table><tr><th></th>{letters}</tr>"
    for r in rows:
        cls = "h" if r == 1 else ""
        cells = ""
        for c in cols:
            x = ws.cell(r, c)
            mark = "in" if x.fill.fgColor.rgb.endswith("FFFF00") else ""
            text = html.escape(show(x.value, x.number_format))
            style = "white-space:normal;max-width:420px" if len(text) > 45 else ""
            cells += f"<td class='{mark}' style='{style}'>{text}</td>"
        out += f"<tr class='{cls}'><th>{r}</th>{cells}</tr>"
    return out + "</table>"

views.update({
    "xl_summary": excel_view("Summary", range(1, 14), range(1, 3)),
    "xl_check": excel_view("Data_Check", range(1, 9), range(1, 4)),
    "xl_params": excel_view("Parameters", range(1, 9), range(1, 3)),
    "xl_calc": excel_view("Calc", range(1, 9), range(8, 17)),
    "xl_plan": excel_view("Reorder_Plan", range(1, 21), range(1, 9)),
    "xl_risk": excel_view("Stockout_Risk", range(1, 17), range(1, 10)),
    "xl_breaks": excel_view("S03_Summary", range(1, 10), range(1, 9)),
    "xl_backtest": excel_view("Backtest", range(1, 9), range(1, 7)),
    "xl_forecast": excel_view("Forecast", range(1, 9), range(1, 4)),
    "xl_budget": excel_view("Budget", range(1, 8), range(1, 8)),
    "xl_scen": excel_view("Scenario_S03", range(1, 9), range(1, 9)),
})
ws = formulas["Calc"]
f = pd.DataFrame([(ws.cell(1, c).value, ws.cell(2, c).coordinate, ws.cell(2, c).value) for c in (13, 14, 15, 16, 17, 18, 20)],
                 columns=["Показник", "Клітинка", "Формула"])
views["xl_formulas"] = "<div class=bar>reorder_plan.xlsx — формули аркуша Calc, рядок 2</div>" + table(f)

with sync_playwright() as p:
    b = p.chromium.launch(); page = b.new_page(viewport={"width": 960, "height": 200}, device_scale_factor=1.7)
    for name, body in views.items():
        page.set_content(CSS + f"<div class=box>{body}</div>")
        page.locator(".box").screenshot(path=str(F / f"{name}.png"))
    b.close()
