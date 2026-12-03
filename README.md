# План дозамовлення складу (Inventory Reorder Planning)

Розв'язок відкритого практичного завдання: Philip Bachas-Daunert,
https://github.com/hihipy/data-analyst-assessments (CC BY-NC-SA 4.0). Дані синтетичні.
Виконано з допомогою ШІ, див. output/ai_use_log.docx.

## Потік даних
input/*.xlsx -> Python (pandas) -> SQLite (sql/*.sql) -> розрахунки (src/plan.py) -> output/reorder_plan.xlsx

## Запуск
    pip install -r requirements.txt
    playwright install chromium
    python main.py        # потрібен LibreOffice

## Що показувати
1. output/memo.docx: висновки та рішення.
2. output/reorder_plan.xlsx: Summary, Reorder_Plan, Calc (формули), Data_Check.
3. sql/: очищення, календар попиту, ABC із віконною функцією.
4. src/plan.py: точка замовлення, EOQ, прогноз дефіциту, цінові знижки.

## Розширення понад оригінальне завдання
Бектест (жовтень–грудень), порівняння прогнозів, оптимізація замовлень за бюджетом: src/extensions.py.
