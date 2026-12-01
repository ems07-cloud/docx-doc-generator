"""Проверка ИНН по контрольной сумме (приказ ФНС: 10 знаков — юрлицо, 12 — ИП/физлицо)."""
W10 = (2, 4, 10, 3, 5, 9, 4, 6, 8)
W11 = (7, 2, 4, 10, 3, 5, 9, 4, 6, 8)
W12 = (3, 7, 2, 4, 10, 3, 5, 9, 4, 6, 8)


def _check(digits: list[int], weights: tuple[int, ...]) -> int:
    return sum(w * d for w, d in zip(weights, digits)) % 11 % 10


def inn_error(inn: str) -> str | None:
    """None, если ИНН верный; иначе причина простыми словами."""
    if not inn.isdigit() or len(inn) not in (10, 12):
        return f"ИНН «{inn}» должен состоять из 10 или 12 цифр"
    d = [int(c) for c in inn]
    ok = (d[9] == _check(d, W10)) if len(d) == 10 else \
         (d[10] == _check(d, W11) and d[11] == _check(d, W12))
    return None if ok else f"ИНН {inn}: не сходится контрольная сумма (опечатка в цифрах)"


def inn_complete(prefix: str) -> str:
    """Дописывает контрольные цифры к 9 (юрлицо) или 10 (ИП) цифрам — для вымышленных примеров."""
    d = [int(c) for c in prefix]
    if len(d) == 9:
        return prefix + str(_check(d, W10))
    d.append(_check(d, W11))
    return prefix + str(d[10]) + str(_check(d, W12))
