"""Сумма и дата прописью по-русски."""
from datetime import date
from decimal import ROUND_HALF_UP, Decimal

ONES = ["", "один", "два", "три", "четыре", "пять", "шесть", "семь", "восемь", "девять"]
ONES_F = ["", "одна", "две"] + ONES[3:]
TEENS = ["десять", "одиннадцать", "двенадцать", "тринадцать", "четырнадцать", "пятнадцать",
         "шестнадцать", "семнадцать", "восемнадцать", "девятнадцать"]
TENS = ["", "", "двадцать", "тридцать", "сорок", "пятьдесят", "шестьдесят", "семьдесят",
        "восемьдесят", "девяносто"]
HUNDREDS = ["", "сто", "двести", "триста", "четыреста", "пятьсот", "шестьсот", "семьсот",
            "восемьсот", "девятьсот"]
MONTHS = ["января", "февраля", "марта", "апреля", "мая", "июня", "июля", "августа",
          "сентября", "октября", "ноября", "декабря"]
RUB = ("рубль", "рубля", "рублей")
KOP = ("копейка", "копейки", "копеек")


def plural(n: int, forms: tuple[str, str, str]) -> str:
    """1 рубль, 2 рубля, 5 рублей, 21 рубль, 111 рублей."""
    if 11 <= n % 100 <= 14:
        return forms[2]
    return forms[0] if n % 10 == 1 else forms[1] if 2 <= n % 10 <= 4 else forms[2]


def _triplet(n: int, feminine: bool) -> list[str]:
    out = [HUNDREDS[n // 100]]
    if n % 100 >= 20:
        out += [TENS[n % 100 // 10], (ONES_F if feminine else ONES)[n % 10]]
    elif n % 100 >= 10:
        out.append(TEENS[n % 100 - 10])
    else:
        out.append((ONES_F if feminine else ONES)[n % 10])
    return [w for w in out if w]


def number_words(n: int, feminine: bool = False) -> str:
    if n == 0:
        return "ноль"
    parts: list[str] = []
    for size, forms, fem in ((10**9, ("миллиард", "миллиарда", "миллиардов"), False),
                             (10**6, ("миллион", "миллиона", "миллионов"), False),
                             (10**3, ("тысяча", "тысячи", "тысяч"), True)):
        q, n = divmod(n, size)
        if q:
            parts += _triplet(q, fem) + [plural(q, forms)]
    parts += _triplet(n, feminine)
    return " ".join(parts)


def amount_words(amount: Decimal) -> str:
    """Сумма прописью: «Сто двадцать тысяч рублей 00 копеек»."""
    amount = Decimal(amount).quantize(Decimal("0.01"), ROUND_HALF_UP)
    if amount < 0:
        raise ValueError("сумма не может быть отрицательной")
    rub, kop = divmod(int(amount * 100), 100)
    text = number_words(rub)
    return f"{text[0].upper()}{text[1:]} {plural(rub, RUB)} {kop:02d} {plural(kop, KOP)}"


def date_words(d: date) -> str:
    return f"{d.day} {MONTHS[d.month - 1]} {d.year} г."
