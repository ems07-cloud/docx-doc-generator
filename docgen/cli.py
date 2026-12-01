import argparse
import sys
from pathlib import Path

from .pipeline import format_report, run
from .sample import make_sample_table
from .templates import build_templates


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="docgen", description="Договоры и акты из таблицы Excel по шаблонам Word")
    ap.add_argument("table", nargs="?", help="Excel-файл со сделками")
    ap.add_argument("--templates", default="templates", help="папка с contract.docx и act.docx")
    ap.add_argument("--out", default="out", help="куда складывать готовые документы")
    ap.add_argument("--start", type=int, default=1, help="с какого номера нумеровать документы")
    ap.add_argument("--make-samples", action="store_true", help="создать примеры шаблонов и таблицы")
    a = ap.parse_args(argv)
    if a.make_samples:
        table = a.table or "deals.xlsx"
        build_templates(a.templates)
        make_sample_table(table)
        print(f"Созданы шаблоны в папке {a.templates} и таблица {table}")
        return 0
    if not a.table or not Path(a.table).exists():
        ap.error("укажите существующий Excel-файл (или --make-samples для примера)")
    print(format_report(run(a.table, a.templates, a.out, a.start)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
