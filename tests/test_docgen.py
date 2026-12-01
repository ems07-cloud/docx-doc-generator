from datetime import date
from decimal import Decimal

import pytest
from docx import Document

from docgen.filler import PLACEHOLDER, UnfilledPlaceholders, fill_document, replace_in_paragraph
from docgen.pipeline import check_row, run
from docgen.sample import make_sample_table
from docgen.templates import build_templates
from docgen.validate import inn_complete, inn_error
from docgen.words import amount_words, date_words, number_words, plural


# ---- сумма и дата прописью ----
def test_plural_endings():
    forms = ("рубль", "рубля", "рублей")
    cases = {1: "рубль", 2: "рубля", 5: "рублей", 11: "рублей", 21: "рубль", 22: "рубля", 111: "рублей", 112: "рублей"}
    assert {n: plural(n, forms) for n in cases} == cases


def test_amount_words_rubles_and_kopecks():
    assert amount_words(Decimal("1")) == "Один рубль 00 копеек"
    assert amount_words(Decimal("2.01")) == "Два рубля 01 копейка"
    assert amount_words(Decimal("21.22")) == "Двадцать один рубль 22 копейки"
    assert amount_words(Decimal("111.15")) == "Сто одиннадцать рублей 15 копеек"
    assert amount_words(Decimal("0.5")) == "Ноль рублей 50 копеек"


def test_amount_words_thousands_are_feminine():
    assert amount_words(Decimal("145000")) == "Сто сорок пять тысяч рублей 00 копеек"
    assert amount_words(Decimal("2000")) == "Две тысячи рублей 00 копеек"
    assert number_words(1_001_021) == "один миллион одна тысяча двадцать один"


def test_amount_words_rejects_negative():
    with pytest.raises(ValueError):
        amount_words(Decimal("-1"))


def test_date_words():
    assert date_words(date(2026, 12, 1)) == "1 декабря 2026 г."
    assert date_words(date(2026, 3, 8)) == "8 марта 2026 г."


# ---- ИНН ----
def test_inn_checksum_10_and_12():
    assert inn_error("9901010018") is None          # 10 знаков (вымышленный, контрольная цифра верна)
    assert inn_error("990102003098") is None        # 12 знаков
    assert inn_complete("990101001") == "9901010018"
    assert "контрольная сумма" in inn_error("9901010019")
    assert "контрольная сумма" in inn_error("990102003099")
    assert "контрольная сумма" in inn_error("990102003008")   # ошибка в 11-й цифре


def test_inn_wrong_length_or_letters():
    assert "10 или 12" in inn_error("12345")
    assert "10 или 12" in inn_error("77070838ab")


# ---- подстановка меток ----
def _paragraph_with_runs(*texts, bold=()):
    doc = Document()
    p = doc.add_paragraph()
    for i, t in enumerate(texts):
        p.add_run(t).bold = i in bold
    return doc, p


def test_placeholder_split_across_runs_keeps_formatting():
    doc, p = _paragraph_with_runs("Клиент: ", "{{cli", "ent_na", "me}}", " — ок", bold=(1, 2, 3))
    replace_in_paragraph(p, {"client_name": "ООО «Ромашка»"})
    assert p.text == "Клиент: ООО «Ромашка» — ок"
    assert [r.bold for r in p.runs][0] is False      # обычный текст остался обычным
    assert p.runs[1].bold is True                    # значение получило жирный шрифт метки
    assert p.runs[4].text == " — ок" and not p.runs[4].bold


def test_two_placeholders_one_split_in_one_paragraph():
    doc, p = _paragraph_with_runs("№ {{a}} от {{da", "te}}.")
    replace_in_paragraph(p, {"a": "7", "date": "1 декабря"})
    assert p.text == "№ 7 от 1 декабря."


def test_unfilled_placeholder_is_error():
    doc, p = _paragraph_with_runs("Договор {{contract_no}} для {{unknown}}")
    with pytest.raises(UnfilledPlaceholders) as e:
        fill_document(doc, {"contract_no": "Д-1"})
    assert e.value.names == ["unknown"]


def test_placeholders_in_table_cells_are_filled():
    doc = Document()
    cell = doc.add_table(rows=1, cols=1).rows[0].cells[0]
    cell.paragraphs[0].add_run("{{x")
    cell.paragraphs[0].add_run("}}")
    fill_document(doc, {"x": "готово"})
    assert doc.tables[0].rows[0].cells[0].text == "готово"


# ---- проверки строк ----
GOOD = {"client": "ООО «Тест»", "inn": inn_complete("990101001"), "address": "г. Тула", "director": "директор Н. Н.",
        "services": "Работа | 2 | 1000,50", "vat": "20%", "date": date(2026, 12, 1)}


def test_good_row_passes():
    deal, errors = check_row(GOOD)
    assert errors == [] and deal.items[0].total == Decimal("2001.00")


def test_bad_rows_are_rejected_with_reason():
    cases = [({"inn": "9901010019"}, "контрольная сумма"), ({"address": ""}, "«Адрес»"),
             ({"services": "Работа | 1 | -100"}, "отрицательная цена"),
             ({"services": "Работа | 0 | 100"}, "больше нуля"),
             ({"vat": "двадцать"}, "НДС"), ({"date": "вчера"}, "дата")]
    for change, part in cases:
        deal, errors = check_row({**GOOD, **change})
        assert deal is None and any(part in e for e in errors), change


# ---- весь конвейер ----
@pytest.fixture
def produced(tmp_path):
    build_templates(tmp_path / "t")
    make_sample_table(tmp_path / "deals.xlsx")
    return tmp_path, run(tmp_path / "deals.xlsx", tmp_path / "t", tmp_path / "out")


def test_pipeline_creates_only_valid_rows_and_reports_reasons(produced):
    tmp, results = produced
    assert [r.ok for r in results].count(True) == 5
    bad = [r for r in results if not r.ok]
    assert len(bad) == 5 and all(r.reasons and not r.files for r in bad)
    assert len(list((tmp / "out").glob("*.docx"))) == 10


def test_numbering_has_no_gaps_and_start_option(produced, tmp_path):
    _, results = produced
    assert [r.number for r in results if r.ok] == [f"Д-2026-00{i}" for i in range(1, 6)]
    again = run(tmp_path / "deals.xlsx", tmp_path / "t", tmp_path / "out2", start=40)
    assert again[0].number == "Д-2026-040"


def test_created_documents_have_no_placeholders_and_correct_totals(produced):
    tmp, _ = produced
    for f in (tmp / "out").glob("*.docx"):
        doc = Document(f)
        text = "\n".join(p.text for p in doc.paragraphs) + "\n".join(c.text for t in doc.tables for r in t.rows for c in r.cells)
        assert not PLACEHOLDER.search(text), f.name
    first = Document(tmp / "out" / "dogovor_001.docx")
    rows = [[c.text for c in r.cells] for r in first.tables[0].rows]
    assert rows[1][:2] == ["1", "Разработка Telegram-бота"] and rows[2][1] == "Подключение оплаты"
    assert rows[-3][4] == "145 000,00" and rows[-2] == ["", "НДС 20%", "", "", "29 000,00"]
    assert rows[-1][4] == "174 000,00"
    assert any("Сто семьдесят четыре тысячи рублей 00 копеек" in p.text for p in first.paragraphs)


def test_no_vat_document_says_so(produced):
    tmp, _ = produced
    doc = Document(tmp / "out" / "dogovor_002.docx")
    assert any("НДС не облагается" in p.text for p in doc.paragraphs)
    assert doc.tables[0].rows[-2].cells[4].text == "без НДС"


def test_template_with_unknown_label_skips_row_and_leaves_no_files(tmp_path):
    build_templates(tmp_path / "t")
    tpl = Document(tmp_path / "t" / "act.docx")
    tpl.add_paragraph("Паспорт: {{passport}}")
    tpl.save(tmp_path / "t" / "act.docx")
    make_sample_table(tmp_path / "deals.xlsx")
    results = run(tmp_path / "deals.xlsx", tmp_path / "t", tmp_path / "out")
    assert not any(r.ok for r in results)
    assert any("{{passport}}" in " ".join(r.reasons) for r in results)
    assert list((tmp_path / "out").glob("*.docx")) == []
