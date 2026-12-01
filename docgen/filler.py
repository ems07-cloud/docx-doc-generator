"""Подстановка меток {{name}} в документ Word с сохранением оформления."""
import copy
import re

from docx.table import _Row

PLACEHOLDER = re.compile(r"\{\{\s*(\w+)\s*\}\}")


class UnfilledPlaceholders(Exception):
    def __init__(self, names):
        self.names = sorted(set(names))
        super().__init__("остались незаполненные метки: " + ", ".join("{{%s}}" % n for n in self.names))


def iter_paragraphs(parent):
    """Все абзацы, включая ячейки таблиц (и вложенные таблицы)."""
    yield from parent.paragraphs
    for table in parent.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from iter_paragraphs(cell)


def all_paragraphs(doc):
    yield from iter_paragraphs(doc)
    for s in doc.sections:
        yield from iter_paragraphs(s.header)
        yield from iter_paragraphs(s.footer)


def replace_in_paragraph(p, values: dict) -> None:
    """Word часто рвёт метку на несколько «run» («{{cli» + «ent_name}}»): склеиваем текст,
    ищем метку, а замену кладём в первый затронутый run — его шрифт и остаётся."""
    pos = 0
    while True:
        runs = p.runs
        text = "".join(r.text for r in runs)
        m = next((m for m in PLACEHOLDER.finditer(text, pos) if m.group(1) in values), None)
        if m is None:
            return
        start, end = m.span()
        value = str(values[m.group(1)])
        offset, first, last = 0, None, None
        for k, r in enumerate(runs):
            if first is None and start < offset + len(r.text):
                first, s_in = k, start - offset
            if end <= offset + len(r.text):
                last, e_in = k, end - offset
                break
            offset += len(r.text)
        if first == last:
            runs[first].text = runs[first].text[:s_in] + value + runs[first].text[e_in:]
        else:
            runs[first].text = runs[first].text[:s_in] + value
            for k in range(first + 1, last):
                runs[k].text = ""
            runs[last].text = runs[last].text[e_in:]
        pos = start + len(value)


def fill_table(doc, rows: list[dict], bold_from: int) -> None:
    """Находит таблицу со строкой-образцом {{service}}, размножает её по числу строк, образец удаляет.
    С номера bold_from (итоговые строки) текст делается жирным."""
    for table in doc.tables:
        sample = next((r for r in table.rows
                       if any("{{service}}" in c.text for c in r.cells)), None)
        if sample is None:
            continue
        for i, values in enumerate(rows):
            tr = copy.deepcopy(sample._tr)
            sample._tr.addprevious(tr)
            row = _Row(tr, table)
            for cell in row.cells:
                for p in cell.paragraphs:
                    replace_in_paragraph(p, values)
                    if i >= bold_from:
                        for r in p.runs:
                            r.bold = True
        sample._tr.getparent().remove(sample._tr)
        return
    raise ValueError("в шаблоне нет таблицы услуг со строкой {{service}}")


def fill_document(doc, values: dict) -> None:
    for p in all_paragraphs(doc):
        replace_in_paragraph(p, values)
    left = [m.group(1) for p in all_paragraphs(doc) for m in PLACEHOLDER.finditer(p.text)]
    if left:
        raise UnfilledPlaceholders(left)
