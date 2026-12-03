# Inventory Reorder Planning

Warehouse replenishment analysis: which SKUs to reorder, how much and when.

## What is inside
- Data cleaning and ABC analysis in SQL (SQLite)
- Safety stock, reorder points and economic order quantity (EOQ) in Python
- Stockout risk, supplier price breaks and a supplier delay scenario
- Backtesting, demand forecast comparison and order optimization under a limited budget
- Excel reorder model with formulas, Word report with charts and screenshots

## Project structure
| Path | Content |
|---|---|
| `input/` | Source data (Excel) |
| `sql/` | Cleaning, demand matrix, ABC analysis, data checks, train/test split |
| `src/plan.py` | Core inventory calculations |
| `src/extensions.py` | Backtest, forecasting, budget optimization |
| `src/build_excel.py` | Excel model |
| `src/build_figures.py` | Charts and screenshots |
| `src/build_report.py` | Word report |
| `tests/` | Automated tests |
| `output/` | Results |

## What to read
1. `output/Inventory_Reorder_Report.docx`: full report with findings and recommendations (in Ukrainian)
2. `output/reorder_plan.xlsx`: sheets `Summary`, `Reorder_Plan`, `Calc`, `Data_Check`, `Backtest`, `Budget`
3. `sql/`: queries, including ABC analysis with window functions
4. `src/plan.py` and `src/extensions.py`: calculation logic

## How to run
Requirements: Python 3 and [LibreOffice](https://www.libreoffice.org/) (used to calculate Excel formulas).

```bash
pip install -r requirements.txt
playwright install chromium
python main.py
```

On macOS, if LibreOffice is not found:

```bash
export PATH="/Applications/LibreOffice.app/Contents/MacOS:$PATH"
```

Run tests:

```bash
python -m pytest
```

## Data source
Synthetic dataset by Philip Bachas-Daunert, [data-analyst-assessments](https://github.com/hihipy/data-analyst-assessments), [CC BY-NC-SA 4.0](https://creativecommons.org/licenses/by-nc-sa/4.0/).
