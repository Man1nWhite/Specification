#!/usr/bin/env python3
"""Блок-схема одного БУ, построенная из спецификации (CSV), а не нарисованная вручную.

Каждый блок — группа позиций спецификации. Количество на один БУ считается как
qty_total / 36 из той же строки CSV, что и Excel/Word. Выход:
  * SVG (основной, редактируемый);
  * PNG той же схемы для вставки в Word (растеризатора SVG в окружении нет).

Схема — предложение исполнителя по составу позиций, не электрическая схема соединений.
"""

from __future__ import annotations

from pathlib import Path
from xml.sax.saxutils import escape

BU_COUNT = 36

# (заголовок, позиции спецификации или (), заливка, колонка, строка)
BLOCKS: list[tuple[str, tuple[int, ...], str, int, int]] = [
    ("Ввод 3~ 380 В", (), "#fff5e0", 0, 0),
    ("Преобразователь частоты", (1,), "#eef4ff", 1, 0),
    ("Контроллер", (2,), "#eef4ff", 2, 0),
    ("Коммутатор", (11,), "#eef4ff", 3, 0),
    ("Автоматы и контакторы", (5, 6, 7, 8, 4), "#eef4ff", 1, 1),
    ("Модули расширения", (3,), "#eef4ff", 2, 1),
    ("Реле и перемычки", (9, 10), "#eef4ff", 3, 1),
    ("Источник питания", (14,), "#fff5e0", 0, 2),
    ("Аккумуляторы", (27,), "#fff5e0", 1, 2),
    ("Обогрев и вентиляция", (15, 16, 17, 22, 23), "#eef4ff", 2, 2),
    ("Оператор на двери", (18, 19, 20, 21, 24, 26), "#eef4ff", 3, 2),
    ("Зонды T1–T5, O2", (), "#f2f2f2", 1, 3),
    ("Датчик давления", (25,), "#f2f2f2", 2, 3),
    ("Связь с БК", (), "#f2f2f2", 3, 3),
]

# Связи (индекс блока-источника, индекс блока-приёмника, подпись)
LINKS: list[tuple[int, int, str]] = [
    # только соседние по сетке блоки: линии строго горизонтальные или вертикальные
    (0, 1, ""),  # ввод -> ПЧ
    (1, 2, ""),  # ПЧ -> контроллер
    (2, 3, ""),  # контроллер -> коммутатор
    (1, 4, ""),  # ПЧ -> автоматы и контакторы
    (2, 5, ""),  # контроллер -> модули расширения
    (4, 5, ""),  # автоматы -> модули (питание / сигналы)
    (5, 6, ""),  # модули -> реле
    (5, 9, ""),  # модули -> обогрев и вентиляция
    (6, 10, ""),  # реле -> оператор на двери
    (9, 10, ""),  # обогрев -> оператор
    (7, 8, ""),  # источник -> АКБ
    (0, 7, "24 В"),  # ввод -> источник (вертикаль через пустую ячейку)
]

COL_X = [60, 480, 900, 1320]
ROW_Y = [130, 300, 470, 640]
BOX_W, BOX_H = 340, 120


def per_bu(rows: list[dict], pos: int) -> float:
    for r in rows:
        if r["pos"] == pos:
            return r["qty_total"] / BU_COUNT
    raise KeyError(f"нет позиции {pos} в спецификации")


def fmt_qty(q: float) -> str:
    return str(int(q)) if float(q).is_integer() else f"{q:g}"


def block_lines(rows: list[dict], title: str, pos: tuple[int, ...]) -> list[str]:
    lines = [title]
    if not pos:
        return lines
    items = [f"{p}×{fmt_qty(per_bu(rows, p))}" for p in pos]
    for i in range(0, len(items), 4):
        chunk = items[i : i + 4]
        prefix = "поз. " if i == 0 else ""
        lines.append(prefix + ", ".join(chunk))
    return lines


def geometry(rows: list[dict]) -> list[dict]:
    out = []
    for title, pos, fill, col, row in BLOCKS:
        out.append(
            {
                "x": COL_X[col],
                "y": ROW_Y[row],
                "w": BOX_W,
                "h": BOX_H,
                "fill": fill,
                "lines": block_lines(rows, title, pos),
            }
        )
    return out


def write_svg(rows: list[dict], path: Path) -> None:
    W, H = 1720, 900
    boxes = geometry(rows)
    parts = [
        (
            f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" '
            f'viewBox="0 0 {W} {H}" font-family="DejaVu Sans, Arial, sans-serif">'
        ),
        f'<rect x="0" y="0" width="{W}" height="{H}" fill="white"/>',
        f'<rect x="40" y="40" width="{W - 80}" height="{H - 80}" fill="none" stroke="black" stroke-width="3"/>',
        '<text x="60" y="90" font-size="24" font-weight="bold">'
        + escape(
            "БУ СКИОКК — блок-схема одного шкафа (из спецификации). Предложение, не чертёж."
        )
        + "</text>",
    ]
    for a, b, label in LINKS:
        ba, bb = boxes[a], boxes[b]
        x1, y1 = _center_edge(ba, bb, start=True)
        x2, y2 = _center_edge(ba, bb, start=False)
        parts.append(
            f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="black" stroke-width="2"/>'
        )
        if label:
            parts.append(
                f'<text x="{(x1 + x2) // 2 + 6}" y="{(y1 + y2) // 2 - 6}" font-size="15" '
                f'fill="#333">{escape(label)}</text>'
            )
    for box in boxes:
        parts.append(
            f'<rect x="{box["x"]}" y="{box["y"]}" width="{box["w"]}" height="{box["h"]}" '
            f'fill="{box["fill"]}" stroke="black" stroke-width="2"/>'
        )
        for i, line in enumerate(box["lines"]):
            size, weight = (18, "bold") if i == 0 else (15, "normal")
            parts.append(
                f'<text x="{box["x"] + 10}" y="{box["y"] + 28 + i * 24}" font-size="{size}" '
                f'font-weight="{weight}">{escape(line)}</text>'
            )
    parts.append(
        '<text x="60" y="790" font-size="15">'
        + escape(
            f"Всего БУ: {BU_COUNT} (К1 — 16, К2 — 10, К3 — 10). Количества — на один БУ."
        )
        + "</text>"
    )
    parts.append(
        '<text x="60" y="818" font-size="15">'
        + escape("Блоки и связи — по спецификации; проверяйте по чертежам.")
        + "</text>"
    )
    parts.append("</svg>")
    path.write_text("\n".join(parts) + "\n", encoding="utf-8")


def _center_edge(a: dict, b: dict, start: bool) -> tuple[int, int]:
    """Точка на границе блока a (start) или b (не start), ближайшая к центру другого."""
    box = a if start else b
    other = b if start else a
    cx, cy = box["x"] + box["w"] // 2, box["y"] + box["h"] // 2
    ox, oy = other["x"] + other["w"] // 2, other["y"] + other["h"] // 2
    if abs(ox - cx) >= abs(oy - cy):
        x = box["x"] + box["w"] if ox > cx else box["x"]
        return x, cy
    y = box["y"] + box["h"] if oy > cy else box["y"]
    return cx, y


def write_png(rows: list[dict], path: Path) -> None:
    from PIL import Image, ImageDraw, ImageFont

    W, H = 1720, 900
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    try:
        small = ImageFont.truetype("DejaVuSans.ttf", 15)
        bold = ImageFont.truetype("DejaVuSans-Bold.ttf", 18)
        title = ImageFont.truetype("DejaVuSans-Bold.ttf", 24)
    except OSError:
        small = bold = title = ImageFont.load_default()

    d.rectangle([40, 40, W - 40, H - 40], outline="black", width=3)
    d.text(
        (60, 62),
        "БУ СКИОКК — блок-схема одного шкафа (из спецификации). Предложение, не чертёж.",
        fill="black",
        font=title,
    )
    boxes = geometry(rows)
    for a, b, label in LINKS:
        x1, y1 = _center_edge(boxes[a], boxes[b], start=True)
        x2, y2 = _center_edge(boxes[a], boxes[b], start=False)
        d.line([x1, y1, x2, y2], fill="black", width=2)
        if label:
            d.text(
                ((x1 + x2) // 2 + 6, (y1 + y2) // 2 - 22),
                label,
                fill="#333",
                font=small,
            )
    for box in boxes:
        x, y, w, h = box["x"], box["y"], box["w"], box["h"]
        d.rectangle([x, y, x + w, y + h], outline="black", width=2, fill=box["fill"])
        for i, line in enumerate(box["lines"]):
            f = bold if i == 0 else small
            d.text((x + 10, y + 12 + i * 24), line, fill="black", font=f)
    d.text(
        (60, 790),
        f"Всего БУ: {BU_COUNT} (К1 — 16, К2 — 10, К3 — 10). Количества — на один БУ.",
        fill="black",
        font=small,
    )
    d.text(
        (60, 818),
        "Блоки и связи — по спецификации; проверяйте по чертежам.",
        fill="black",
        font=small,
    )
    img.save(path)
