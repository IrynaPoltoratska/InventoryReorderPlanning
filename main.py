"""Один запуск: Excel -> обчислення формул -> графіки та зображення -> Word-звіт."""
import shutil, subprocess, sys, tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent

def step(script):
    print("→", script); subprocess.run([sys.executable, str(ROOT / "src" / script)], check=True)

def recalculate():
    office = shutil.which("soffice") or shutil.which("libreoffice")
    if not office:
        sys.exit("Встановіть LibreOffice: без нього формули в Excel не мають збережених значень для звіту.")
    book = ROOT / "output" / "reorder_plan.xlsx"
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([office, "--headless", "--convert-to", "xlsx", "--outdir", tmp, str(book)], check=True, capture_output=True)
        shutil.copy(Path(tmp) / book.name, book)

if __name__ == "__main__":
    (ROOT / "output").mkdir(exist_ok=True)
    step("build_excel.py"); recalculate(); step("build_figures.py"); step("build_report.py")
    print("Готово: output/")
