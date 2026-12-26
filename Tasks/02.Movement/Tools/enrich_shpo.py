"""Заполняет пропуски перед выгрузкой РУХ, сохраняя проверенные значения."""

import json
import re
import sys
from collections import defaultdict

from extract_order import SHPO_PATH, position_label, text_id
from openpyxl import load_workbook


def norm(value):
    return " ".join(str(value or "").casefold().replace("’", "'").split())


def unique(values):
    return next(iter(values)) if len(values) == 1 else ""


def duty_term(row):
    """Для закрытия сохраняем срок исходной записи, для допуска проверяем текст."""
    if row.get("Посада.Своя") == "ТПОС":
        return "Інше"
    previous = row.get("Термін") or ""
    if row.get("Здавання") or row.get("Здавання.Наказ"):
        return previous
    text = norm(row.get("Текст наказу"))
    if re.search(r"\b(?:покласти на|замість|заміщає|заміщує|на (?:час|період) (?:тимчасової )?(?:відсутності|відпустки|відрядження|лікування)|до повернення)\b", text):
        return "Інше"
    terms = {"4М" if match[1] else "6М" for match in re.finditer(r"\b(не\s*)?вакантн\w*\s+посад\w*\b", text)}
    return unique(terms) or "Інше"


def enrich(records, duties, book):
    names = defaultdict(set)
    people = defaultdict(set)
    positions = defaultdict(set)
    ranks = defaultdict(set)
    substitutions = defaultdict(set)
    titles = defaultdict(set)

    def register(number, name):
        if number and name:
            names[number].add(name)
            people[norm(name)].add(number)

    for row in book["АЛФ"].iter_rows(min_row=2, max_col=6, values_only=True):
        number = text_id(row[0])
        register(number, row[1])
        for form in row[3:]:
            if number and form:
                people[norm(form)].add(number)

    staff = book["ОС"].values
    header = next(staff)
    columns = [header.index(k) for k in ("ІПН", "Прізвище, ім’я, по батькові", "Військове звання фактично", "Код посади", "ІПН ТВО", "Прізвище, ім’я, по батькові ТВО")]
    for row in staff:
        number, name, rank, code, deputy, deputy_name = (row[i] for i in columns)
        number, deputy = text_id(number), text_id(deputy)
        register(number, name)
        register(deputy, deputy_name)
        if number and rank:
            ranks[number].add(rank)
        if number and code:
            positions[number].add(position_label(code))
        if deputy and code:
            substitutions[deputy].add(position_label(code))

    for code, *forms in book["Посади"].iter_rows(min_row=2, max_col=5, values_only=True):
        for form in forms:
            if code and form:
                titles[norm(form)].add(position_label(code))

    for row in [*records, *duties]:
        name = norm(row.get("ПІБ"))
        number = text_id(row.get("ІПН") or row.get("Поля", {}).get("ІН"))
        candidates = people[name]
        # Временный ИД сохраняется даже при найденном совпадении по полному ПІБ.
        key = number if number in candidates or not name else ""
        if not key and (not number or not number.isdigit()):
            key = unique(candidates)
        if key:
            if not number:
                row["ІПН"] = key
            canonical = unique(names[key])
            if canonical and (not name or name == norm(canonical) or len(candidates) == 1):
                row["ПІБ"] = canonical
            if not row.get("Звання"):
                row["Звання"] = unique(ranks[key])
            field = "Посада.Своя" if row.get("Лист", "ТВО") == "ТВО" else "Посада"
            if not row.get(field):
                row[field] = unique(positions[key])
        if row.get("Лист") == "Прибули" and row.get("ІПН"):
            row.setdefault("Поля", {}).setdefault("ІН", row["ІПН"])

    for row in duties:
        # На ТВО временно прибывший состав обозначается отдельно от кодов движения.
        if row.get("Посада.Своя") in ("ТП", "A1C") or str(row.get("Посада.Своя", "")).startswith("A1C"):
            row["Посада.Своя"] = "ТПОС"
        row["Термін"] = duty_term(row)
        if row.get("Посада.Заміщує"):
            continue
        # Ищем полную должность после формулировки о замещении, исключая собственную.
        text = norm(row.get("Текст наказу"))
        matches = set()
        for part in re.split(r"за (?:не\s*)?вакантною посадою |за посадою |тимчасове виконання обов'язків ", text)[1:]:
            title = re.split(r"[,.;]| покласти на | з \d+ ", part, maxsplit=1)[0].strip()
            matches.update(titles.get(title, ()))
        number = text_id(row.get("ІПН"))
        if not matches and number in people[norm(row.get("ПІБ"))]:
            matches = substitutions[number]
        row["Посада.Заміщує"] = unique(matches)


if __name__ == "__main__":
    data = json.loads(sys.stdin.buffer.read())
    workbook = load_workbook(SHPO_PATH, read_only=True, data_only=True)
    try:
        enrich(data["records"], data["tvo"], workbook)
    finally:
        workbook.close()
    sys.stdout.buffer.write(json.dumps(data, ensure_ascii=False).encode("utf-8"))