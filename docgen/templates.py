"""Шаблоны Word создаются кодом. Метки нарочно разорваны на несколько run, как это делает Word."""
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

SELLER = "ООО «Вектор-Сервис»"


def _doc() -> Document:
    doc = Document()
    doc.styles["Normal"].font.name = "Times New Roman"
    doc.styles["Normal"].font.size = Pt(12)
    return doc


def _para(doc, parts, align=None, size=None):
    """parts — список (текст, жирный): каждый кусок — отдельный run со своим оформлением."""
    p = doc.add_paragraph()
    if align:
        p.alignment = align
    for text, bold in parts:
        run = p.add_run(text)
        run.bold = bold
        if size:
            run.font.size = Pt(size)
    return p


def _services_table(doc):
    t = doc.add_table(rows=2, cols=5)
    t.style = "Table Grid"
    for cell, title in zip(t.rows[0].cells, ["№", "Наименование", "Кол-во", "Цена, руб.", "Сумма, руб."]):
        cell.text = ""
        cell.paragraphs[0].add_run(title).bold = True
    for i, (cell, key) in enumerate(zip(t.rows[1].cells, ["n", "service", "qty", "price", "sum"])):
        cell.text = ""
        p = cell.paragraphs[0]
        p.add_run("{{" + key[:1])          # метка в двух кусках: «{{s» + «ervice}}»
        p.add_run(key[1:] + "}}")
        if i >= 2:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for row in t.rows:
        for i, w in enumerate([1.2, 7.5, 2, 2.8, 3.0]):
            row.cells[i].width = Pt(w * 28.35)
    return t


def build_contract(path) -> None:
    doc = _doc()
    C = WD_ALIGN_PARAGRAPH.CENTER
    _para(doc, [("ДОГОВОР № ", True), ("{{contr", True), ("act_no}}", True)], C, 14)
    _para(doc, [("г. Москва", False), ("\t\t\t\t\t\t", False), ("{{contract_date_words}}", False)])
    _para(doc, [(f"{SELLER}, в лице директора Иванова И. И. (далее — Исполнитель), и ", False),
                ("{{client_", True), ("name}}", True), (", ИНН ", False), ("{{client_inn}}", False),
                (", адрес: {{client_address}}, в лице ", False), ("{{director}}", False),
                (" (далее — Заказчик), заключили настоящий договор о нижеследующем.", False)])
    _para(doc, [("1. Исполнитель обязуется оказать, а Заказчик принять и оплатить следующие услуги:", False)])
    _services_table(doc)
    _para(doc, [("2. Общая стоимость услуг: ", False), ("{{total_pay}} руб.", True),
                (" ({{total_words}}). {{vat_line}}", False)])
    _para(doc, [("3. Оплата производится в течение 5 банковских дней с даты подписания договора.", False)])
    _para(doc, [("4. Услуги оказываются в течение 14 дней; факт оказания оформляется актом № ", False),
                ("{{act_no}}", False), (".", False)])
    _para(doc, [("Исполнитель: ", True), (SELLER, False), ("\t\t", False),
                ("Заказчик: ", True), ("{{client_name}}", False)])
    doc.save(path)


def build_act(path) -> None:
    doc = _doc()
    C = WD_ALIGN_PARAGRAPH.CENTER
    _para(doc, [("АКТ № {{act", True), ("_no}} выполненных работ", True)], C, 14)
    _para(doc, [("{{act_date_words}}", False)])
    _para(doc, [("По договору № {{contract_no}} от {{contract_date_words}} Исполнитель ", False),
                (SELLER, True), (" выполнил, а Заказчик ", False), ("{{client_name}}", True),
                (" (ИНН {{client_inn}}) принял следующие услуги:", False)])
    _services_table(doc)
    _para(doc, [("Всего оказано услуг на сумму ", False), ("{{total_pay}} руб.", True),
                (" ({{total_words}}). {{vat_line}}", False)])
    _para(doc, [("Услуги оказаны в полном объёме и в срок. Претензий по объёму, качеству и срокам нет.", False)])
    _para(doc, [("Исполнитель: ", True), (SELLER, False), ("\t\t", False),
                ("Заказчик: ", True), ("{{director}}", False)])
    doc.save(path)


def build_templates(folder) -> None:
    from pathlib import Path
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    build_contract(folder / "contract.docx")
    build_act(folder / "act.docx")
