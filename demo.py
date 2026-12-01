"""Демонстрация: шаблоны и таблица создаются кодом (вымышленные фирмы), затем выпускаются документы.
Запуск:  python demo.py   ->  папка demo_out/ с договорами и актами и отчёт в консоли."""
from pathlib import Path

from docgen.pipeline import format_report, run
from docgen.sample import make_sample_table
from docgen.templates import build_templates

WORK = Path(__file__).parent / "demo_out"

if __name__ == "__main__":
    WORK.mkdir(exist_ok=True)
    build_templates(WORK / "templates")
    make_sample_table(WORK / "deals.xlsx")
    results = run(WORK / "deals.xlsx", WORK / "templates", WORK / "documents")
    print(format_report(results))
    print(f"\nГотовые файлы: {WORK / 'documents'}")
