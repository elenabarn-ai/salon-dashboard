"""Create a synthetic workbook and build the demo dashboard."""

from datetime import date
from pathlib import Path
import subprocess
import sys

from openpyxl import Workbook


root = Path(__file__).resolve().parent
source = root / "demo.xlsx"
book = Workbook()
sales = book.active
sales.title = "Лист1"
sales.append(["Дата", "Подразделение", "Факт", "клиентов", "Наличные",
              "По карте", "Перевод", "Партнёр А", "Партнёр Б"])
for month in (10, 11):
    for day in range(1, 29):
        for index, salon in enumerate(("Салон А", "Салон Б")):
            clients = 5 + (day + month + index * 3) % 10
            cash = (day % 4) * 700
            card = clients * 1600
            transfer = (day % 3) * 800
            partner_a = 900 if day % 3 == 0 else 0
            partner_b = 1200 if day % 4 == 0 else 0
            sales.append([date(2026, month, day), salon, cash+card+transfer+partner_a+partner_b,
                          clients, cash, card, transfer, partner_a, partner_b])
expenses = book.create_sheet("Расходы")
expenses.append(["Дата", "Подразделение", "Статья", "Сумма"])
for month in (10, 11):
    expenses.append([date(2026, month, 1), "Салон А", "Аренда", 43000])
    expenses.append([date(2026, month, 1), "Салон Б", "Аренда", 51000])
    expenses.append([date(2026, month, 19), "Общие", "Реклама", 18000])
book.save(source)
subprocess.run([sys.executable, str(root / "update_dashboard.py"), "--source", str(source),
                "--output", str(root / "demo.html")], check=True)
