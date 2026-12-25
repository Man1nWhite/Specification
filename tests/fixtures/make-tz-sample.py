#!/usr/bin/env python3
"""Генерация tests/fixtures/tz-sample.pdf — синтетического ТЗ для регрессии T26.

В PDF нет данных заказчика: 2 контроллерные пары, таблица А.2 в том же
структурном виде, что у finished job, и подпись Табл. 4.11 с «по 2 ЦП».
Сгенерированный файл закоммичен, чтобы тесты не зависели от fpdf2.

    python3 -m pip install fpdf2
    python3 tests/fixtures/make-tz-sample.py
"""

from fpdf import FPDF

FONT = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
OUT = "tests/fixtures/tz-sample.pdf"

PAGES = [
    "TZ-NEW-777\nАСУ ТП нового объекта\nРедакция 1 от 15.01.2027\nЗаказчик: ООО Ромашка",
    "Состав каналов приведён в Табл. А.2 приложения А.\n"
    "Состав техсредств — в таблице 4.11.",
    "Таблица А.2 — Каналы по контроллерам\n"
    "КП-1 100 / 120 50 / 60 80 / 96 20 / 24 10 5 3 2\n"
    "КП-2 60 / 72 30 / 36 40 / 48 10 / 12 6 2 1 1\n"
    "Итого 160 / 192 80 / 96 120 / 144 30 / 36 16 7 4 3",
    "Таблица 4.11 — Предварительный состав технических средств\n"
    "Резервированные контроллерные пары (по 2 ЦП): КП-1, КП-2",
]

pdf = FPDF(format="A4")
pdf.set_auto_page_break(False)
pdf.add_font("D", "", FONT)
for body in PAGES:
    pdf.add_page()
    pdf.set_font("D", size=9)
    pdf.multi_cell(0, 5, body)
pdf.output(OUT)
print(f"written {OUT}")
