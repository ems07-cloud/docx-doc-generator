"""Чтение таблицы, проверки до создания, выпуск договоров и актов, отчёт."""
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

from docx import Document
from openpyxl import load_workbook

from .filler import UnfilledPlaceholders, fill_document, fill_table
from .validate import inn_error
from .words import amount_words, date_words

COLUMNS = {"Клиент": "client", "ИНН": "inn", "Адрес": "address", "Подписант": "director",
           "Услуги": "services", "НДС": "vat", "Дата сделки": "date"}
TITLES = {v: k for k, v in COLUMNS.items()}
CENT = Decimal("0.01")
ACT_AFTER_DAYS = 14


@dataclass
class Item:
    name: str
    qty: Decimal
    price: Decimal

    @property
    def total(self) -> Decimal:
        return (self.qty * self.price).quantize(CENT, ROUND_HALF_UP)


@dataclass
class Deal:
    client: str
    inn: str
    address: str
    director: str
    items: list[Item]
    vat_rate: Decimal | None
    day: date


@dataclass
class Result:
    row_no: int
    client: str
    reasons: list[str] = field(default_factory=list)
    files: list[str] = field(default_factory=list)
    number: str = ""

    @property
    def ok(self) -> bool:
        return not self.reasons


def money(x: Decimal) -> str:
    return f"{x:,.2f}".replace(",", " ").replace(".", ",")


def _num(text: str) -> Decimal:
    return Decimal(text.strip().replace(" ", "").replace(",", "."))


def read_table(path) -> list[tuple[int, dict]]:
    """Строки таблицы: (номер строки в Excel, значения по ключам). Пустые строки пропускаются."""
    ws = load_workbook(path, data_only=True).active
    head = [str(c.value or "").split("(")[0].strip() for c in ws[1]]
    rows = []
    for no, cells in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        raw = {COLUMNS[h]: v for h, v in zip(head, cells) if h in COLUMNS}
        if any(v not in (None, "") for v in raw.values()):
            rows.append((no, raw))
    return rows


def _parse_items(text: str, errors: list[str]) -> list[Item]:
    items = []
    for chunk in filter(None, (c.strip() for c in text.replace("\n", ";").split(";"))):
        parts = [p.strip() for p in chunk.split("|")]
        if len(parts) != 3 or not parts[0]:
            errors.append(f"услуга «{chunk}»: нужен формат «название | количество | цена»")
            continue
        try:
            qty, price = _num(parts[1]), _num(parts[2])
        except InvalidOperation:
            errors.append(f"услуга «{parts[0]}»: количество или цена — не число")
            continue
        if qty <= 0:
            errors.append(f"услуга «{parts[0]}»: количество должно быть больше нуля")
        elif price < 0:
            errors.append(f"услуга «{parts[0]}»: отрицательная цена ({money(price)})")
        else:
            items.append(Item(parts[0], qty, price))
    return items


def _parse_day(value, errors: list[str]) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    try:
        return datetime.strptime(value, "%d.%m.%Y").date()
    except ValueError:
        errors.append(f"дата «{value}» не распознана (нужно ДД.ММ.ГГГГ)")
        return None


def check_row(raw: dict) -> tuple[Deal | None, list[str]]:
    """Все проверки до создания файлов. Возвращает сделку или список причин отказа."""
    errors: list[str] = []
    text = {}
    for key, title in TITLES.items():
        v = raw.get(key)
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        text[key] = "" if v is None else (v if isinstance(v, date) else str(v).strip())
        if text[key] == "":
            errors.append(f"не заполнено поле «{title}»")
    if text["inn"]:
        errors += filter(None, [inn_error(text["inn"])])
    day = _parse_day(text["date"], errors) if text["date"] else None
    rate, vat = None, str(text["vat"]).lower().replace(" ", "").rstrip("%")
    if vat and vat not in ("безндс", "нет"):
        try:
            rate = _num(vat)
            if not 0 < rate < 100:
                raise InvalidOperation
        except InvalidOperation:
            errors.append(f"НДС «{text['vat']}»: укажите ставку (например 20%) или «без НДС»")
    items = _parse_items(str(text["services"]), errors) if text["services"] else []
    if errors:
        return None, errors
    return Deal(text["client"], text["inn"], text["address"], text["director"], items, rate, day), []


def build_values(deal: Deal, n: int) -> dict:
    year = deal.day.year
    total = sum((i.total for i in deal.items), Decimal(0))
    vat = (total * deal.vat_rate / 100).quantize(CENT, ROUND_HALF_UP) if deal.vat_rate else Decimal(0)
    pay = total + vat
    vat_title = f"НДС {deal.vat_rate.normalize():f}%" if deal.vat_rate else "НДС"
    rows = [{"n": i, "service": it.name, "qty": f"{it.qty.normalize():f}",
             "price": money(it.price), "sum": money(it.total)} for i, it in enumerate(deal.items, 1)]
    rows += [{"n": "", "service": "Итого", "qty": "", "price": "", "sum": money(total)},
             {"n": "", "service": vat_title, "qty": "", "price": "",
              "sum": money(vat) if deal.vat_rate else "без НДС"},
             {"n": "", "service": "Всего к оплате", "qty": "", "price": "", "sum": money(pay)}]
    return {
        "contract_no": f"Д-{year}-{n:03d}", "act_no": f"А-{year}-{n:03d}",
        "contract_date_words": date_words(deal.day),
        "act_date_words": date_words(deal.day + timedelta(days=ACT_AFTER_DAYS)),
        "client_name": deal.client, "client_inn": deal.inn, "client_address": deal.address,
        "director": deal.director, "total_pay": money(pay), "total_words": amount_words(pay),
        "vat_line": f"В том числе {vat_title}: {money(vat)} руб." if deal.vat_rate else "НДС не облагается.",
        "_rows": rows,
    }


def make_document(template, values: dict, out) -> None:
    doc = Document(template)
    fill_table(doc, values["_rows"], bold_from=len(values["_rows"]) - 3)
    fill_document(doc, values)   # бросает UnfilledPlaceholders, если метка осталась
    doc.save(out)


def run(table, templates, out_dir, start: int = 1) -> list[Result]:
    out_dir, templates = Path(out_dir), Path(templates)
    out_dir.mkdir(parents=True, exist_ok=True)
    results, n = [], start
    for row_no, raw in read_table(table):
        res = Result(row_no, str(raw.get("client") or "—"))
        deal, res.reasons = check_row(raw)
        if deal:
            values = build_values(deal, n)
            try:
                for kind, tpl in (("dogovor", "contract.docx"), ("akt", "act.docx")):
                    target = out_dir / f"{kind}_{n:03d}.docx"
                    make_document(templates / tpl, values, target)
                    res.files.append(target.name)
                res.number = values["contract_no"]
                n += 1                # номер тратится только на успешные документы
            except UnfilledPlaceholders as e:
                res.reasons.append(f"{tpl}: {e}")
                for f in res.files:
                    (out_dir / f).unlink(missing_ok=True)
                res.files = []
        results.append(res)
    return results


def format_report(results: list[Result]) -> str:
    done = [r for r in results if r.ok]
    lines = [f"Создано: {len(done)} (по 2 документа), пропущено: {len(results) - len(done)}", ""]
    for r in results:
        if r.ok:
            lines.append(f"  [создано]   строка {r.row_no}: {r.client} — {r.number}, файлы: {', '.join(r.files)}")
        else:
            lines.append(f"  [пропущено] строка {r.row_no}: {r.client} — " + "; ".join(r.reasons))
    return "\n".join(lines)
