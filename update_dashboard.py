"""Build an independent HTML report from the saved Excel workbook."""

import argparse
from collections import defaultdict
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, ROUND_HALF_UP
from hashlib import sha256
from io import BytesIO
import json
import logging
import math
import msvcrt
import os
from pathlib import Path
import re
from tempfile import NamedTemporaryFile

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent
NOVOSIBIRSK = timezone(timedelta(hours=7))
SALONS = ("Салон А", "Салон Б")
SHARED = "Общие"
CATEGORIES = ("Аренда", "Зарплата", "Реклама", "Текущие расходы", "Прочие разовые расходы")
SALES_FIELDS = ("дата", "подразделение", "факт", "клиентов", "наличные",
                "покарте", "перевод", "партнёра", "партнёрб")
EXPENSE_FIELDS = ("дата", "подразделение", "статья", "сумма")


def header(value):
    return re.sub(r"[^а-яёa-z]", "", str(value or "").casefold().split("(")[0])


def read_rows(sheet, fields):
    rows = enumerate(sheet.values, 1)
    for number, row in rows:
        names = [header(value) for value in row]
        if set(fields).issubset(names):
            if any(names.count(field) > 1 for field in fields):
                raise ValueError(f"{sheet.title}: повтор обязательного заголовка в строке {number}")
            columns = [names.index(field) for field in fields]
            break
    else:
        raise ValueError(f"{sheet.title}: не найдены обязательные заголовки {', '.join(fields)}")
    for number, row in rows:
        values = [row[column] for column in columns]
        if any(value is not None and value != "" for value in values):
            yield f"{sheet.title}, строка {number}", values


def day(value, location):
    if not isinstance(value, date):
        raise ValueError(f"{location}: укажите дату Excel")
    return value.strftime("%Y-%m"), value.day


def number(value, location, field):
    if isinstance(value, bool) or not isinstance(value, (float, int)) or not math.isfinite(value):
        raise ValueError(f"{location}: некорректное значение «{field}»")
    return value


def cents(value, location, field):
    return int((Decimal(str(number(value, location, field))) * 100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def extract(content):
    book = load_workbook(BytesIO(content), read_only=True, data_only=True)
    try:
        sales = defaultdict(lambda: defaultdict(dict))
        expenses = defaultdict(lambda: defaultdict(dict))
        for location, values in read_rows(book["Лист1"], SALES_FIELDS):
            raw_date, salon, fact, clients, *payments = values
            month, date_number = day(raw_date, location)
            if salon not in SALONS:
                raise ValueError(f"{location}: неизвестное подразделение {salon!r}")
            missing = clients is None or clients == ""
            if not missing:
                clients = number(clients, location, "клиентов")
                if clients < 0 or int(clients) != clients:
                    raise ValueError(f"{location}: число клиентов должно быть целым и неотрицательным")
            amounts = [
                0 if value is None or value == "" else cents(value, location, field)
                for field, value in zip(SALES_FIELDS[4:], payments)
            ]
            line = [cents(fact, location, "Факт"), 0 if missing else int(clients),
                    sum(amounts[:3]), *amounts[3:], int(missing)]
            aggregate = sales[month][salon].setdefault(date_number, [0] * len(line))
            for index, value in enumerate(line):
                aggregate[index] += value
            if missing:
                logging.warning("%s: не заполнено число клиентов", location)

        if not sales:
            raise ValueError("Лист1: отсутствуют продажи")
        for salons in sales.values():
            for days in salons.values():
                for line in days.values():
                    for index in (0, 2, 3, 4):
                        line[index] /= 100

        if "Расходы" in book.sheetnames:
            for location, values in read_rows(book["Расходы"], EXPENSE_FIELDS):
                raw_date, salon, category, amount = values
                month, _ = day(raw_date, location)
                if salon not in (*SALONS, SHARED) or category not in CATEGORIES:
                    raise ValueError(f"{location}: проверьте подразделение и статью расходов")
                group = expenses[month][salon]
                group[category] = group.get(category, 0) + cents(amount, location, "Сумма")
        return {"sales": sales, "expenses": expenses, "categories": CATEGORIES}
    finally:
        book.close()


def signature(path):
    stats = path.stat()
    return stats.st_size, stats.st_mtime_ns


def build(source, output, force):
    template = ROOT / "dashboard.template.html"
    before = signature(source)
    content = source.read_bytes()
    if signature(source) != before:
        raise ValueError("Книга изменилась во время чтения. Повторите импорт после сохранения.")
    layout = template.read_bytes()
    version = sha256(content + sha256(layout + Path(__file__).read_bytes()).digest()).hexdigest()
    marker = f"<!-- salon-version:{version} -->"
    if output.exists() and not force:
        with output.open(encoding="utf-8") as current:
            current.readline()
            if current.readline().rstrip() == marker:
                logging.info("Книга и шаблон без изменений")
                return

    payload = extract(content)
    payload["updated"] = datetime.now(NOVOSIBIRSK).isoformat(timespec="seconds")
    data = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).replace("<", r"\u003c")
    fragment = layout.decode("utf-8").replace("__SALON_PAYLOAD__", data)
    page = (
        '<!doctype html>\n' + marker + '\n<html lang="ru"><head><meta charset="utf-8">'
        '<meta name="viewport" content="width=device-width,initial-scale=1">'
        '<title>Студия массажа</title>'
        '<style>body{margin:0;padding:clamp(8px,3vw,28px);background:#faf9f7}'
        'main{max-width:1100px;margin:auto}</style></head><body><main>'
        + fragment + '</main></body></html>\n'
    )
    if signature(source) != before:
        raise ValueError("Книга изменилась во время расчёта. Предыдущий выпуск сохранён.")
    temporary = None
    try:
        with NamedTemporaryFile("w", encoding="utf-8", newline="\n", dir=output.parent, delete=False) as stream:
            temporary = Path(stream.name)
            stream.write(page)
        os.replace(temporary, output)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)
    logging.info("Отчёт обновлён. Периоды: %s", ", ".join(sorted(payload["sales"])))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, default=ROOT / "sales.xlsx")
    parser.add_argument("--output", type=Path, default=ROOT / "dashboard.html")
    parser.add_argument("--log", type=Path, default=ROOT / "dashboard-update.log")
    parser.add_argument("--force", action="store_true")
    args = parser.parse_args()
    if args.source.resolve() == args.output.resolve():
        parser.error("Путь отчёта должен отличаться от пути книги")
    logging.Formatter.converter = lambda *unused: datetime.now(NOVOSIBIRSK).timetuple()
    logging.basicConfig(level=logging.INFO, format="%(asctime)s UTC+7 %(levelname)s %(message)s",
                        handlers=[logging.FileHandler(args.log, encoding="utf-8"), logging.StreamHandler()])
    try:
        with args.output.with_suffix(".lock").open("a+b") as lock:
            lock.seek(0)
            try:
                msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError:
                logging.info("Обновление уже выполняется")
                return 0
            build(args.source, args.output, args.force)
        return 0
    except Exception as error:
        logging.error("Отчёт не обновлён: %s", error)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
