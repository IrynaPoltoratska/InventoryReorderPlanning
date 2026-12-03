"""Word-звіт. Таблиці та основні цифри беруться з розрахунку."""
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm, RGBColor, Emu
from PIL import Image
import plan as P
import extensions as E

R = P.results(); t, best, sc, plan = R["t"], R["best"], R["sc"], R["plan"]
F = P.ROOT / "output" / "fig"
money = lambda x: f"${x:,.0f}".replace(",", " ")
num = lambda x: f"{x:,.0f}".replace(",", " ")

doc = Document()
s = doc.sections[0]
s.page_width, s.page_height = Cm(21), Cm(29.7)
s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(2)
doc.styles["Normal"].font.name = "Calibri"; doc.styles["Normal"].font.size = Pt(11)
for name, size in [("Title", 22), ("Heading 1", 15), ("Heading 2", 12)]:
    st = doc.styles[name]; st.font.name = "Calibri"; st.font.size = Pt(size); st.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")

def P_(text, style=None):
    p = doc.add_paragraph(style=style)
    for i, part in enumerate(text.split("**")):
        p.add_run(part).bold = i % 2 == 1
    return p
H1 = lambda x: doc.add_heading(x, 1)
H2 = lambda x: doc.add_heading(x, 2)
B = lambda x: P_(x, "List Bullet")

pic = 0
def image(name, caption, width=17.0, max_h=21.0):
    global pic; pic += 1
    w, h = Image.open(F / f"{name}.png").size
    width = min(width, max_h * w / h)
    doc.add_picture(str(F / f"{name}.png"), width=Cm(width))
    p = doc.paragraphs[-1]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.keep_with_next = True
    c = doc.add_paragraph(); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = c.add_run(f"Рисунок {pic}. {caption}"); r.italic = True; r.font.size = Pt(9)

def table(rows):
    tb = doc.add_table(rows=len(rows), cols=len(rows[0])); tb.style = "Light Grid Accent 1"
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            cell = tb.cell(i, j); cell.text = str(v)
            for r in cell.paragraphs[0].runs: r.font.size = Pt(9); r.bold = i == 0
    head = OxmlElement("w:tblHeader"); tb.rows[0]._tr.get_or_add_trPr().append(head)
    doc.add_paragraph()

order_value = plan.order_value.sum()
risk = t[t.stockout_date.notna()].sort_values("stockout_date")
abc = t.groupby("abc").value.agg(["count", "sum"])
upg = ["SKU-1050", "SKU-1113"]
upgraded = order_value - plan.loc[upg].order_value.sum() + (best.loc[upg].qty * best.loc[upg].unit_price).sum()
extra = ((best.qty - best.base_qty) / 2 * best.unit_price).sum()
extra_ss = sc.extra_ss_value.sum()

doc.add_heading("План дозамовлення складу", 0)
P_("Практичне аналітичне завдання Inventory Reorder Planning | Python, SQL, Excel")
P_("Дата планування: 01.01.2026. Дані за 2025 рік, навчальні (синтетичні). Автор завдання: Philip Bachas-Daunert, github.com/hihipy/data-analyst-assessments, ліцензія CC BY-NC-SA 4.0.")

H1("1. Завдання")
P_("Дистриб'ютор промислових товарів має 150 товарних позицій (SKU) від п'яти постачальників. Потрібно на основі попиту за 2025 рік визначити, що і скільки замовити, де є ризик дефіциту, чи вигідні цінові знижки та як вплине затримка поставок.")
table([["Аркуш вхідного файлу", "Що містить"], ["Daily_Demand", "Продажі та повернення по днях"], ["SKU_Master", "Довідник товарів: ціна, ящик, термін поставки, мінімальне замовлення"], ["On_Hand", "Залишки на складі"], ["Open_POs", "Відкриті замовлення постачальникам"], ["Price_Breaks", "Знижки за обсяг постачальника S03"], ["Parameters", "Параметри розрахунку"]])

H1("2. Головні результати")
table([["Показник", "Значення"], ["Активних SKU", len(t)], ["Річна вартість споживання", money(t.value.sum())], ["SKU, які треба замовити зараз", len(plan)], ["Вартість замовлень за EOQ", money(order_value)], ["SKU з прогнозованим дефіцитом", len(risk)], ["Річна економія на знижках S03", money(best.saving.sum())], ["Додатковий страховий запас при затримці S03", money(extra_ss)]])
image("xl_summary", "Аркуш Summary", 14)

H1("3. Як працює рішення")
table([["Крок", "Інструмент", "Результат"], ["1. Читання вхідного Excel", "Python, pandas", "Таблиці в пам'яті"], ["2. Завантаження в базу", "Python, SQLite", "Реляційна база"], ["3. Очищення, календар, ABC, перевірки", "SQL", "Чистий денний попит"], ["4. Запаси, план, ризики, знижки", "Python", "Розрахункові таблиці"], ["5. Звіт", "Python, openpyxl", "Excel із формулами"], ["6. Графіки та документ", "matplotlib, python-docx", "Цей звіт"]])

H1("4. Перевірка та очищення даних (SQL)")
table([["Проблема", "Обсяг", "Рішення"], ["Немає рядків за дні без продажів", "увесь попит", "Додано нулі: 365 днів на кожен SKU"], ["Кількість у ящиках (CS)", "772 рядки, 9 SKU", "Помножено на кількість штук у ящику"], ["Повернення", "233 рядки", "Виключено з попиту"], ["Дубль SKU-1017 з двома цінами", "1 рядок", "Взято першу ціну $4.24; потрібне підтвердження"], ["Знятий із продажу SKU-1149", "1 SKU", "Виключено з плану"], ["Відкрите замовлення PO-7056 на нього", "240 шт.", "Рекомендовано скасувати"]])
P_("**Чому важливі нульові дні:** якщо рахувати середнє лише за наявними рядками, попит буде завищений, а список замовлень зайво великий.")
image("sql4", "SQL: перевірка якості даних")
image("sql1", "SQL: очищення довідника та денного попиту")
image("sql2", "SQL: повний календар попиту (рекурсивний CTE)")
image("xl_check", "Excel: аркуш Data_Check")

H1("5. Аналіз попиту та ABC-класифікація")
P_("ABC ділить товари за річною вартістю споживання: A формує до 80% накопиченої вартості, B до 95%, C решту.")
table([["Клас", "SKU", "Річна вартість"]] + [[k, int(r["count"]), money(r["sum"])] for k, r in abc.iterrows()])
image("sql3", "SQL: ABC-класифікація з віконною функцією")
image("abc", "Накопичена частка вартості споживання", 16)
image("demand", "Сумарний попит за місяцями", 16)

H1("6. Параметри запасів")
table([["Показник", "Формула", "Пояснення"], ["Страховий запас", "SS = z × σ × √L", "Захист від коливань попиту"], ["Точка замовлення", "ROP = d × L + SS", "Рівень, на якому пора замовляти"], ["Оптимальна партія", "EOQ = √(2 × D × S / (h × c))", "Баланс витрат на замовлення та зберігання"], ["Позиція запасу", "на складі + відкриті замовлення", "Порівнюється з ROP"]])
P_("z = 1,645 (рівень сервісу 95%), S = $75, h = 25% на рік, d і σ — середній денний попит та його відхилення, L — термін поставки в днях, D — річний попит, c — ціна. Партію округлено до повних ящиків і не менше мінімального замовлення.")
H2("Код розрахунку на Python")
code = (P.ROOT / "src" / "plan.py").read_text(encoding="utf-8")
a, b = code.index('    t["ss"]'), code.index("    # Ризик")
p = doc.add_paragraph(); r = p.add_run(code[a:b].rstrip()); r.font.name = "Courier New"; r.font.size = Pt(8)
image("xl_params", "Excel: вхідні параметри", 11)
image("xl_calc", "Excel: фрагмент розрахунків на аркуші Calc")
image("xl_formulas", "Excel: формули, за якими рахуються показники")

H1("7. План замовлення")
P_(f"Замовити зараз потрібно **{len(plan)} SKU на {money(order_value)}**.")
table([["SKU", "Клас", "Позиція", "ROP", "Замовити, шт.", "Вартість"]] + [[i, r.abc, num(r.position), num(r.rop), num(r.order_qty), money(r.order_value)] for i, r in plan.sort_values("order_value", ascending=False).iterrows()])
P_("Для SKU-1050 і SKU-1113 одна партія EOQ не піднімає запас вище точки замовлення, тому для них потрібна більша партія.")
image("xl_plan", "Excel: аркуш Reorder_Plan")

H1("8. Ризик дефіциту")
P_(f"На складі менше, ніж очікуваний попит за термін поставки, у {(t.on_hand_units < t.mean_d * t.lead_time_days).sum()} SKU. З урахуванням дат відкритих замовлень залишок закінчується раніше, ніж прийде нове замовлення, у **{len(risk)} SKU**. Прогноз використовує середній денний попит.")
table([["SKU", "Клас", "Залишок", "Термін поставки, днів", "Прогнозована дата", "У плані замовлення"]] + [[i, r.abc, num(r.on_hand_units), int(r.lead_time_days), r.stockout_date.strftime("%d.%m.%Y"), "так" if r.reorder else "ні, прискорити PO"] for i, r in risk.iterrows()])
image("xl_risk", "Excel: аркуш Stockout_Risk")

H1("9. Цінові знижки постачальника S03")
P_(f"Для кожного SKU порівняно річні витрати TC(Q) = D × c + (D / Q) × S + (Q / 2) × h × c. Річна економія проти EOQ за базовою ціною: **{money(best.saving.sum())}**. Якщо врахувати, що частина партій уже отримує знижку, додаткова економія становить **{money(best.saving_vs_current.sum())}**. Потрібно близько {money(extra)} додаткового середнього запасу.")
top = best.sort_values("saving", ascending=False).head(4)
table([["SKU", "Партія EOQ", "Найкраща партія", "Ціна", "Економія за рік", "Днів попиту"]] + [[i, num(r.base_qty), num(r.qty), f"${r.unit_price:.2f}", money(r.saving), num(r.qty / t.loc[i].annual * 365)] for i, r in top.iterrows()])
image("breaks", "Економія від цінових знижок", 16)
image("xl_breaks", "Excel: аркуш S03_Summary")

H1("10. Сценарій: S03 затримує поставки на 7 днів")
P_(f"Потрібно ще **{money(extra_ss)}** страхового запасу. Додатково доведеться замовляти SKU: {', '.join(sc.index[sc.newly_triggered])}.")
image("xl_scen", "Excel: аркуш Scenario_S03")

X = E.run(R)
sm, acc, bud = X["summary"], X["acc"], X["budget"].set_index("budget")
pct = lambda x: f"{x:.1%}"
label = lambda n: {"task": "Правило завдання", "selected": "Вибір методу для кожного SKU"}.get(n, E.NAMES.get(n))
task, ma = sm.loc["task"], sm.loc["ma56"]

H1("11. Розширення: перевірка на минулих даних")
P_("Розділи 11–13 додано **понад оригінальне завдання**. Параметри розраховано за січень–вересень, а правило перевірено день за днем на жовтні–грудні 2025 року. Припущення: стартовий запас дорівнює страховому запасу плюс одна партія; незадоволений попит втрачається; термін поставки сталий; перегляд запасу щоденний, за потреби замовляється кілька партій.")
P_(f"Правило із завдання виконало **{task.fill_rate:.2%}** попиту в штуках. Частка циклів поставки без дефіциту становила **{task.cycle_service:.1%}** за цільового рівня сервісу 95%. Дефіцит виник у {int(task.sku_with_stockout)} SKU.")
table([["Правило", "Виконаний попит", "Цикли без дефіциту", "SKU з дефіцитом", "Втрачений попит (за собівартістю)", "Середній запас"]] + [[label(n), f"{r.fill_rate:.2%}", pct(r.cycle_service), int(r.sku_with_stockout), money(r.lost_value), money(r.avg_inventory)] for n, r in sm.iterrows()])
image("sql5", "SQL: розділення на навчальний і тестовий періоди")
image("xl_backtest", "Excel: аркуш Backtest")

H1("12. Розширення: прогноз попиту")
P_("Кожен прогноз на день використовує лише попередні дні. Метод для окремого SKU вибрано за липень–вересень, тобто без тестових даних. WAPE показує сумарну помилку прогнозу попиту за термін поставки відносно фактичного попиту (у вартості); зміщення більше нуля означає завищений прогноз.")
table([["Метод", "WAPE", "Зміщення"]] + [[label(n), pct(r.wape), pct(r.bias)] for n, r in acc.iterrows()])
image("tradeoff", "Компроміс між запасом і виконанням попиту за різних z", 16)
image("xl_forecast", "Excel: аркуш Forecast", 9)
sel = sm.loc["selected"]
P_(f"**Висновок.** Ковзне середнє за 56 днів зменшило помилку з {pct(acc.loc['task'].wape)} до {pct(acc.loc['ma56'].wape)} і середній запас на {money(task.avg_inventory - ma.avg_inventory)} ({(1 - ma.avg_inventory / task.avg_inventory):.1%}); виконаний попит змінився з {task.fill_rate:.2%} до {ma.fill_rate:.2%}. Вибір окремого методу для кожного SKU дав WAPE {pct(acc.loc['selected'].wape)}, тобто гірше за ковзне середнє: вибір за коротким літнім періодом не переноситься на осінь. Перевагу ковзного середнього видно вже за тестовими результатами, тому її треба підтвердити на нових даних.")

H1("13. Розширення: замовлення за обмеженого бюджету")
P_("Для кожного SKU розглянуто кілька розмірів партії (від 0,5 до 6 EOQ з урахуванням ящиків і мінімального замовлення). Цінність варіанта: на скільки він зменшує очікуваний дефіцит (за собівартістю) в горизонті «термін поставки + 30 днів», за припущення нормального розподілу попиту. Цілочисельна оптимізація (SciPy) вибирає не більше одного варіанта на SKU в межах бюджету.")
table([["Бюджет", "Просте правило: захищено", "Оптимізація: захищено", "SKU в оптимальному наборі"]] + [[money(b), money(r.rule_protected), money(r.opt_protected), int(r.opt_sku)] for b, r in bud.iterrows()])
image("budget", "Захищений попит залежно від бюджету", 16)
image("xl_budget", "Excel: аркуш Budget")
pick = X["picks"][58840].sort_values("protected", ascending=False)
P_(f"Набір для бюджету {money(58840)}:")
table([["SKU", "Кількість", "Вартість", "Захищений попит"]] + [[r.sku, num(r.qty), money(r.cost), money(r.protected)] for r in pick.itertuples()])
P_("**Обмеження.** Оптимізація виграє за тією метрикою, яку сама максимізує. Вона не враховує витрати зберігання, цінові знижки, прибуток і місткість складу та може пропустити SKU, які вже нижче точки замовлення. Просте правило купує лише партії EOQ з плану, тому понад $117 680 не витрачає.")

H1("14. Рекомендації")
B(f"Затвердити замовлення {len(plan)} SKU на {money(order_value)}.")
B(f"Для SKU-1050 і SKU-1113 замовити по 1 500 шт.; тоді загальна сума плану становитиме близько {money(upgraded)}.")
B("Терміново прискорити поставки для SKU з прогнозованим дефіцитом, почавши з класу A.")
B("Скасувати PO-7056 на знятий із продажу товар.")
B("Узяти знижки для SKU-1050 і SKU-1113 зараз, для SKU-1105 під час наступного замовлення; SKU-1043 замовити, якщо S03 підтвердить затримку.")
B("Домовитися про менше мінімальне замовлення для SKU-1041: 500 шт. майже дорівнюють річному попиту.")
B("Якщо бюджет обмежений половиною плану за EOQ: просте правило бере SKU-1050, 1113, 1010, 1104, 1018, 1148; оптимізація (розділ 13) пропонує SKU-1084 замість 1018 та інші розміри партій.")
B("Перевірити ковзне середнє за 56 днів на нових даних, перш ніж замінювати ним річне середнє.")
B("За обмеженого бюджету використовувати оптимізацію як підказку, а критичні SKU перевіряти вручну.")
H1("15. Ризики та обмеження")
B("Середній попит за рік не враховує сезонність.")
B("Термін поставки вважається сталим.")
B("Дві ціни SKU-1017 і облік у ящиках за січень–квітень (SKU-1001, 1042, 1057, 1114) потрібно перевірити.")
B("Список SKU на аркушах плану оновлюється повторним запуском Python.")
H1("16. Структура проєкту та запуск")
table([["Файл", "Призначення"], ["input/inventory_planning_data.xlsx", "Вхідні дані"], ["sql/01–05", "Очищення, календар, ABC, перевірки, періоди"], ["src/plan.py", "Розрахунки"], ["src/extensions.py", "Бектест, прогноз, бюджет"], ["main.py", "Запуск усього однією командою"], ["tests/", "Автоматичні перевірки"], ["src/build_excel.py", "Excel-звіт"], ["src/build_figures.py", "Графіки та зображення"], ["src/build_report.py", "Word-звіт"], ["output/reorder_plan.xlsx", "Підсумковий Excel"]])
p = doc.add_paragraph(); r = p.add_run("pip install -r requirements.txt\npython main.py        # потрібен LibreOffice для обчислення формул"); r.font.name = "Courier New"; r.font.size = Pt(9)

fp = s.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE"); fp._p.append(fld)
doc.save(P.ROOT / "output" / "Inventory_Reorder_Report.docx")
