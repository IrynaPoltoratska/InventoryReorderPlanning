"""Excel-звіт із живими формулами."""
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
import plan as P
import extensions as E

R = P.results()
t, matrix, po, cand, best, sc = (R[k] for k in ["t", "matrix", "po", "cand", "best", "sc"])
F, B = Font(name="Arial", size=10), Font(name="Arial", size=10, bold=True)
BLUE, YEL, HEAD = Font(name="Arial", size=10, color="0000FF"), PatternFill("solid", fgColor="FFFF00"), PatternFill("solid", fgColor="D9E1F2")
USD, INT, DEC = '$#,##0;($#,##0);-', '#,##0', '#,##0.00'
wb = Workbook()

def sheet(name, heads, widths=None):
    ws = wb.create_sheet(name)
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h); c.font, c.fill = B, HEAD
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[L(j)].width = widths[j-1] if widths else 14
    ws.freeze_panes = "B2"
    return ws

def put(ws, r, c, v, fmt=None, font=F, fill=None):
    x = ws.cell(r, c, v); x.font = font
    if fmt: x.number_format = fmt
    if fill: x.fill = fill
    return x

summary = wb.active; summary.title = "Summary"
codes = list(t.index); n = len(codes); last = n + 1

pa = sheet("Parameters", ["Parameter", "Value"], [34, 16])
for i, (k, v, f) in enumerate([("z-score (95% service level)", P.Z, "0.000"), ("Annual holding cost rate", P.H, "0%"),
        ("Cost to place one order, USD", P.S, USD), ("ABC cutoff A", .80, "0%"), ("ABC cutoff B", .95, "0%"),
        ("S03 extra lead time, days", 7, INT), ("Planning date", "2026-01-01", None)], 2):
    put(pa, i, 1, k); put(pa, i, 2, v, f, BLUE, YEL)
put(pa, 10, 1, "Source: Parameters sheet of the assignment; extra lead time from Part 6.")

dm = sheet("Demand", ["sku"] + list(matrix.columns))
for i, code in enumerate(codes, 2):
    put(dm, i, 1, code)
    for j, v in enumerate(matrix.loc[code].values, 2): put(dm, i, j, int(v))
endcol = L(matrix.shape[1] + 1)

ps = sheet("Open_POs", ["po_id", "sku", "quantity_units", "expected_date"])
for i, r in enumerate(po.itertuples(), 2):
    put(ps, i, 1, r.po_id); put(ps, i, 2, r.sku); put(ps, i, 3, int(r.quantity_units), INT, BLUE); put(ps, i, 4, r.expected_date.date(), "yyyy-mm-dd")

heads = ["sku", "supplier", "unit_cost", "case_pack", "lead_time", "MOQ", "on_hand", "open_PO", "annual_units", "mean_daily",
         "std_daily", "annual_value", "cum_share", "ABC", "safety_stock", "ROP", "EOQ", "order_qty", "position", "reorder",
         "order_value", "still_below_ROP", "SS_value"]
c = sheet("Calc", heads)
for i, code in enumerate(codes, 2):
    r = t.loc[code]
    for j, v, f in [(1, code, None), (2, r.supplier_id, None), (3, float(r.unit_cost_usd), '$#,##0.00'), (4, int(r.case_pack), INT),
                    (5, int(r.lead_time_days), INT), (6, int(r.min_order_qty_units), INT), (7, int(r.on_hand_units), INT)]:
        put(c, i, j, v, f, BLUE if j > 2 else F)
    forms = {8: (f"=SUMIFS(Open_POs!$C:$C,Open_POs!$B:$B,A{i})", INT),
             9: (f"=SUM(Demand!B{i}:{endcol}{i})", INT), 10: (f"=AVERAGE(Demand!B{i}:{endcol}{i})", DEC),
             11: (f"=STDEV(Demand!B{i}:{endcol}{i})", DEC), 12: (f"=I{i}*C{i}", USD),
             13: (f'=SUMIF($L$2:$L${last},">="&L{i})/SUM($L$2:$L${last})', "0.0%"),
             14: (f'=IF(M{i}<=Parameters!$B$5,"A",IF(M{i}<=Parameters!$B$6,"B","C"))', None),
             15: (f"=Parameters!$B$2*K{i}*SQRT(E{i})", DEC), 16: (f"=J{i}*E{i}+O{i}", DEC),
             17: (f"=SQRT(2*I{i}*Parameters!$B$4/(Parameters!$B$3*C{i}))", DEC),
             18: (f"=ROUNDUP(MAX(Q{i},F{i})/D{i},0)*D{i}", INT), 19: (f"=G{i}+H{i}", INT),
             20: (f'=IF(S{i}<=P{i},"YES","no")', None), 21: (f'=IF(T{i}="YES",R{i}*C{i},0)', USD),
             22: (f'=IF(AND(T{i}="YES",S{i}+R{i}<=P{i}),"YES","no")', None), 23: (f"=O{i}*C{i}", USD)}
    for j, (f, fmt) in forms.items(): put(c, i, j, f, fmt)
c.auto_filter.ref = f"A1:W{last}"
row_of = {code: i for i, code in enumerate(codes, 2)}

rp = sheet("Reorder_Plan", ["sku", "supplier", "ABC", "position", "ROP", "order_qty", "order_value", "stockout_date_forecast", "comment"], [12, 10, 7, 11, 11, 11, 13, 22, 55])
plist = R["plan"].sort_values(["stockout_date", "value"], ascending=[True, False])
for i, (code, r) in enumerate(plist.iterrows(), 2):
    k = row_of[code]; put(rp, i, 1, code)
    for j, col, fmt in [(2, "B", None), (3, "N", None), (4, "S", INT), (5, "P", INT), (6, "R", INT), (7, "U", USD)]: put(rp, i, j, f"=Calc!{col}{k}", fmt)
    if pd.notna(r.stockout_date): put(rp, i, 8, r.stockout_date.date(), "yyyy-mm-dd")
    if r.still_below_rop: put(rp, i, 9, "One order is not enough to get above ROP: order more or follow up")
end = len(plist) + 1
put(rp, end+1, 1, "TOTAL", font=B); put(rp, end+1, 7, f"=SUM(G2:G{end})", USD, B)
put(rp, end+3, 1, "SKU list is fixed from the Python run on the base data; quantities and values are formulas. Check the Calc sheet filter after changing inputs.")

rk = sheet("Stockout_Risk", ["sku", "supplier", "ABC", "on_hand", "open_PO", "mean_daily", "lead_time", "forecast_stockout", "in_reorder_plan"])
for i, (code, r) in enumerate(t[t.stockout_date.notna()].sort_values("stockout_date").iterrows(), 2):
    k = row_of[code]; put(rk, i, 1, code)
    for j, col, fmt in [(2, "B", None), (3, "N", None), (4, "G", INT), (5, "H", INT), (6, "J", DEC), (7, "E", INT), (9, "T", None)]: put(rk, i, j, f"=Calc!{col}{k}", fmt)
    put(rk, i, 8, r.stockout_date.date(), "yyyy-mm-dd")
put(rk, i+2, 1, "Forecast: on hand + open POs on their dates - average daily demand, within one lead time (Python).")

pb = sheet("Price_Breaks", ["sku", "candidate_qty", "unit_price", "annual_total_cost", "is_base_EOQ", "best_for_sku"])
for i, r in enumerate(cand.itertuples(), 2):
    k = row_of[r.sku]; put(pb, i, 1, r.sku); put(pb, i, 2, r.qty, INT, BLUE); put(pb, i, 3, r.unit_price, '$#,##0.00', BLUE)
    put(pb, i, 4, f"=Calc!I{k}*C{i}+Calc!I{k}/B{i}*Parameters!$B$4+B{i}/2*Parameters!$B$3*C{i}", USD)
    put(pb, i, 5, "YES" if r.is_base_eoq else "no")
    put(pb, i, 6, f'=IF(D{i}=_xlfn.MINIFS($D$2:$D${len(cand)+1},$A$2:$A${len(cand)+1},A{i}),"BEST","")')
bs = sheet("S03_Summary", ["sku", "EOQ_qty", "EOQ_total_cost", "best_qty", "best_price", "best_total_cost", "annual_saving", "extra_avg_inventory_usd", "saving_if_EOQ_discount_applies"])
m = len(cand) + 1
for i, (code, r) in enumerate(best.sort_values("saving", ascending=False).iterrows(), 2):
    k = row_of[code]; put(bs, i, 1, code); put(bs, i, 2, f"=Calc!R{k}", INT)
    put(bs, i, 3, f"=Calc!I{k}*Calc!C{k}+Calc!I{k}/B{i}*Parameters!$B$4+B{i}/2*Parameters!$B$3*Calc!C{k}", USD)
    put(bs, i, 9, f'=SUMIFS(Price_Breaks!$D$2:$D${m},Price_Breaks!$A$2:$A${m},A{i},Price_Breaks!$E$2:$E${m},"YES")-F{i}', USD)
    put(bs, i, 4, int(r.qty), INT); put(bs, i, 5, float(r.unit_price), '$#,##0.00')
    put(bs, i, 6, f"=_xlfn.MINIFS(Price_Breaks!$D$2:$D${m},Price_Breaks!$A$2:$A${m},A{i})", USD)
    put(bs, i, 7, f"=C{i}-F{i}", USD); put(bs, i, 8, f"=(D{i}-B{i})/2*E{i}", USD)
be = len(best) + 1
put(bs, be+1, 1, "TOTAL", font=B); put(bs, be+1, 7, f"=SUM(G2:G{be})", USD, B); put(bs, be+1, 8, f"=SUM(H2:H{be})", USD, B); put(bs, be+1, 9, f"=SUM(I2:I{be})", USD, B)

s = sheet("Scenario_S03", ["sku", "SS_now", "SS_new", "unit_cost", "extra_SS_value", "ROP_new", "position", "newly_triggered"])
for i, code in enumerate(sc.index, 2):
    k = row_of[code]; put(s, i, 1, code); put(s, i, 2, f"=Calc!O{k}", DEC)
    put(s, i, 3, f"=Parameters!$B$2*Calc!K{k}*SQRT(Calc!E{k}+Parameters!$B$7)", DEC); put(s, i, 4, f"=Calc!C{k}", '$#,##0.00')
    put(s, i, 5, f"=(C{i}-B{i})*D{i}", USD); put(s, i, 6, f"=Calc!J{k}*(Calc!E{k}+Parameters!$B$7)+C{i}", DEC)
    put(s, i, 7, f"=Calc!S{k}", INT); put(s, i, 8, f'=IF(AND(G{i}<=F{i},Calc!T{k}="no"),"YES","no")', None)
se = len(sc) + 1
put(s, se+1, 1, "TOTAL", font=B); put(s, se+1, 5, f"=SUM(E2:E{se})", USD, B)

dq = sheet("Data_Check", ["Проблема", "Рядків", "Як оброблено"], [48, 10, 80])
checks = P.q(R["con"], "04_data_checks.sql").set_index("check_name").rows
items = [("Дубль SKU-1017 у довіднику з різною ціною ($4.24 і $4.75)", "duplicate_sku_rows", "Залишено перший рядок ($4.24). Потрібне підтвердження ціни; ABC-клас і рішення про замовлення не змінюються."),
         ("Попит записано в ящиках (CS), 9 SKU, січень–квітень", "case_unit_rows", "Помножено на case_pack. Для SKU-1001, 1042, 1057, 1114 попит січня–квітня після цього помітно вищий: перевірити облік."),
         ("Повернення (від'ємна кількість)", "return_rows", "Виключено з попиту (повернення не є споживанням)."),
         ("Два записи на SKU за один день (переважно продаж і повернення)", "sku_days_with_2_rows", "Підсумовано за день."),
         ("Дні без записів (SKU-дні)", "sku_days_without_record", "Вважаються нульовим попитом (календарні дні)."),
         ("Знятий із продажу товар (SKU-1149)", "discontinued_sku", "Виключено з ABC і плану."),
         ("Відкритий PO-7056 на знятий товар, 240 шт.", "open_po_for_discontinued", "Рекомендовано скасувати або підтвердити.")]
for i, (a, key, how) in enumerate(items, 2):
    put(dq, i, 1, a); put(dq, i, 2, int(checks[key]), INT); put(dq, i, 3, how)
    for j in (1, 3): dq.cell(i, j).alignment = Alignment(wrap_text=True, vertical="top")

summary.column_dimensions["A"].width = 52; summary.column_dimensions["B"].width = 18
rows = [("Показник", "Значення", None), ("Активних SKU", f"=COUNTA(Calc!A2:A{last})", INT),
        ("Річна вартість споживання", f"=SUM(Calc!L2:L{last})", USD),
        ("SKU класу A", f'=COUNTIF(Calc!N2:N{last},"A")', INT), ("SKU класу B", f'=COUNTIF(Calc!N2:N{last},"B")', INT), ("SKU класу C", f'=COUNTIF(Calc!N2:N{last},"C")', INT),
        ("SKU до замовлення зараз", f'=COUNTIF(Calc!T2:T{last},"YES")', INT), ("Вартість замовлень (EOQ)", f"=SUM(Calc!U2:U{last})", USD),
        ("SKU з прогнозованим дефіцитом до нової поставки", f"=COUNTA(Stockout_Risk!H2:H{int(t.stockout_date.notna().sum())+1})", INT),
        ("Річна економія S03 з урахуванням знижок", f"=S03_Summary!G{be+1}", USD),
        ("Економія, якщо знижка вже діє на EOQ/MOQ", f"=S03_Summary!I{be+1}", USD),
        ("Додатковий середній запас для цієї економії", f"=S03_Summary!H{be+1}", USD),
        ("Додатковий страховий запас, якщо S03 +7 днів", f"=Scenario_S03!E{se+1}", USD)]
for i, (a, v, fmt) in enumerate(rows, 1):
    put(summary, i, 1, a, font=B if i == 1 else F, fill=HEAD if i == 1 else None); put(summary, i, 2, v, fmt, B if i == 1 else F, HEAD if i == 1 else None)
put(summary, 15, 1, "Дата планування: 2026-01-01. Вхідні параметри: аркуш Parameters (жовті клітинки).")
X = E.run(R)
bd = sheet("Backtest_Data", ["policy", "sku", "unit_cost", "demand", "served", "short_days", "avg_stock_units", "lost_value", "avg_stock_value"])
rows_bt = [(name, code, r) for name, df in X["sims"].items() for code, r in df.iterrows()]
for i, (name, code, r) in enumerate(rows_bt, 2):
    for j, v, fmt in [(1, name, None), (2, code, None), (3, float(r.cost), '$#,##0.00'), (4, float(r.demand), INT), (5, float(r.served), INT), (6, int(r.short_days), INT), (7, float(r.avg_stock), DEC)]: put(bd, i, j, v, fmt)
    put(bd, i, 8, f"=(D{i}-E{i})*C{i}", USD); put(bd, i, 9, f"=G{i}*C{i}", USD)
z = len(rows_bt) + 1
bt = sheet("Backtest", ["policy", "description", "fill_rate", "short_days", "lost_value", "avg_inventory_value"], [12, 44, 12, 12, 14, 20])
for i, name in enumerate(X["sims"], 2):
    put(bt, i, 1, name); put(bt, i, 2, E.NAMES.get(name, "Правило завдання (параметри за січ–вер)" if name == "task" else "Метод вибраний для кожного SKU"))
    rng = lambda col: f"Backtest_Data!${col}$2:${col}${z}"
    put(bt, i, 3, f"=SUMIFS({rng('E')},{rng('A')},A{i})/SUMIFS({rng('D')},{rng('A')},A{i})", "0.00%")
    for j, col, fmt in [(4, "F", INT), (5, "H", USD), (6, "I", USD)]: put(bt, i, j, f"=SUMIFS({rng(col)},{rng('A')},A{i})", fmt)
put(bt, len(X["sims"]) + 3, 1, "Симуляція 01.10–31.12.2025. Незадоволений попит втрачається; стартовий запас = SS + одна партія (припущення).")
fc = sheet("Forecast", ["method", "WAPE_lead_time", "bias", "", "sku", "method_selected_on_Jul_Sep"], [14, 18, 12, 3, 12, 28])
for i, (name, r) in enumerate(X["acc"].iterrows(), 2):
    put(fc, i, 1, name); put(fc, i, 2, float(r.wape), "0.0%"); put(fc, i, 3, float(r.bias), "0.0%")
for i, it in enumerate(X["items"], 2):
    put(fc, i, 5, it["sku"]); put(fc, i, 6, it["best"])
picks = [(b, r) for b, df in X["picks"].items() for r in df.itertuples()]
bp = sheet("Budget_Picks", ["budget", "sku", "qty", "unit_cost", "order_cost", "protected_value"])
for i, (b, r) in enumerate(picks, 2):
    put(bp, i, 1, b, USD); put(bp, i, 2, r.sku); put(bp, i, 3, int(r.qty), INT); put(bp, i, 4, float(r.unit_cost), '$#,##0.00')
    put(bp, i, 5, f"=C{i}*D{i}", USD); put(bp, i, 6, float(r.protected), USD)
y = len(picks) + 1
bs2 = sheet("Budget", ["budget", "optimized_spend", "optimized_protected", "simple_rule_spend", "simple_rule_protected", "within_budget", "SKU_count"], [14, 18, 20, 18, 22, 14, 12])
for i, r in enumerate(X["budget"].itertuples(), 2):
    put(bs2, i, 1, int(r.budget), USD, BLUE)
    put(bs2, i, 2, f"=SUMIFS(Budget_Picks!$E$2:$E${y},Budget_Picks!$A$2:$A${y},A{i})", USD)
    put(bs2, i, 3, f"=SUMIFS(Budget_Picks!$F$2:$F${y},Budget_Picks!$A$2:$A${y},A{i})", USD)
    put(bs2, i, 4, float(r.rule_spent), USD); put(bs2, i, 5, float(r.rule_protected), USD)
    put(bs2, i, 6, f'=IF(B{i}<=A{i},"YES","NO")', None); put(bs2, i, 7, f"=COUNTIF(Budget_Picks!$A$2:$A${y},A{i})", INT)
put(bs2, 9, 1, "Вибір SKU робить оптимізація в Python; зміна бюджету тут не перераховує вибір, потрібен повторний запуск.")
for ws in wb: 
    ws.page_setup.orientation = "landscape"
wb.save(P.ROOT / "output" / "reorder_plan.xlsx")
