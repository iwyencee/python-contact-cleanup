"""Conservative deduplication: never merge people solely by a shared phone."""
import re
from collections import defaultdict
from pathlib import Path

from .common import InputError, Report, Table, issue, read_rows, required, text

COLS = ["customer_id", "name", "phone", "email"]


def phone(value):
    raw = text(value)
    if not raw:
        return ""
    if not re.fullmatch(r"\+?[\d\s().\-]+", raw):
        raise InputError("Телефон содержит буквы, добавочный номер или неподдерживаемые символы")
    digits = re.sub(r"\D", "", raw)
    if len(digits) == 10:
        digits = "7" + digits
    elif len(digits) == 11 and digits.startswith("8"):
        digits = "7" + digits[1:]
    if len(digits) != 11 or not digits.startswith("7"):
        raise InputError("Поддерживается телефон +7, 8 или локальный номер из 10 цифр")
    return "+" + digits


def email(value):
    raw = text(value).lower()
    if raw and not re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", raw):
        raise InputError("Некорректный формат email")
    return raw


def build(path: Path) -> Report:
    source = read_rows(path, COLS)
    issues, normalized = [], []
    ids = defaultdict(list)
    for row in source:
        ids[text(row["customer_id"])].append(row)
    for row in source:
        try:
            identifier = required(row["customer_id"], "customer_id")
            if len(ids[identifier]) > 1:
                raise InputError("Повтор customer_id: исправьте идентификаторы")
            name = required(row["name"], "name").title()
            tel, address = phone(row["phone"]), email(row["email"])
            if not tel and not address:
                raise InputError("Нет телефона и email")
            normalized.append((identifier, name, tel, address, row))
        except InputError as exc:
            issues.append(issue(row, str(exc)))
    # Connected components catch phone/email bridges across three or more records.
    parent = list(range(len(normalized)))
    def root(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i
    seen = {}
    for i, row in enumerate(normalized):
        for kind, value in (("phone", row[2]), ("email", row[3])):
            if value:
                key = (kind, value)
                if key in seen:
                    parent[root(i)] = root(seen[key])
                seen[key] = i
    components = defaultdict(list)
    for i, row in enumerate(normalized):
        components[root(i)].append(row)
    clean, duplicates = [], []
    for group in components.values():
        signatures = {(r[1].casefold(), r[2], r[3]) for r in group}
        if len(signatures) > 1:
            for row in group:
                issues.append(issue(row[4], "Общий контакт при разных данных: нужна ручная проверка всей группы"))
            continue
        main = group[0]
        clean.append([*main[:4], main[4]["_row"]])
        for duplicate in group[1:]:
            duplicates.append([duplicate[0], main[0], duplicate[1], duplicate[2], duplicate[3], duplicate[4]["_row"]])
    return Report("Очистка клиентской базы", "Нормализация контактов и удаление только однозначных дублей.",
        {"Исходных записей": len(source), "Чистых записей": len(clean), "Точных дублей": len(duplicates), "На проверку": len(issues)},
        [Table("Чистая база", ["ID клиента", "Имя", "Телефон", "Email", "Строка файла"], clean),
         Table("Дубли", ["Удалённый ID", "Сохранённый ID", "Имя", "Телефон", "Email", "Строка файла"], duplicates)],
        issues, "087D64", ["Телефоны нормализуются по правилам +7. Проверяется формат, а не существование номера или почты.",
        "Email приводится к нижнему регистру. Имена получают регистр Title Case без исправления опечаток.",
        "Пустой и заполненный email при общем телефоне не сливаются автоматически."])
