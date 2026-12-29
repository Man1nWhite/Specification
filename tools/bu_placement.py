#!/usr/bin/env python3
"""Раскладка модулей БУ в шкафу 600 × 600 × 250 мм (мм, по рейкам и монтажной плате).

Размеры шкафа — из ТЗ (корпус VNF66032, 600 × 600 × 250 мм). Ширины модулей ТЗ не даёт:
значения WIDTHS — типовые DIN-ширины (18 мм на модуль) и оценки, помечены в колонке «источник».
Чтобы заменить оценку на данные производителя, поправьте WIDTHS или передайте --widths CSV
(колонки pos,width_mm,source).

Конструкция (предложение исполнителя):
  * монтажная плата 500 × 500 мм (поля 50 мм), рейки TH35 горизонтальные, полезная длина 500 мм;
  * рейка A — силовая часть и защита; рейка B — управление, связь, обогрев;
  * дверца — операторные элементы (отверстия под кнопки, индикаторы, вентилятор);
  * плата вне реек — аккумуляторы, корпусные элементы, держатель.
"""

from __future__ import annotations

import argparse
import csv
from pathlib import Path

CAB_W, CAB_H, CAB_D = 600, 600, 250
MARGIN = 50
RAIL_LEN = CAB_W - 2 * MARGIN  # 500 мм
GAP = 2  # мм между модулями

# pos -> (ширина мм на 1 шт, источник)
WIDTHS: dict[int, tuple[float, str]] = {
    1: (90, "оценка: ПЧ 2,2–3,7 кВт IP20"),
    2: (90, "оценка: контроллер PMP20-60R-E"),
    3: (36, "оценка: модуль PMP-E4AD"),
    4: (45, "типовая: 3-полюсный миниконтактор"),
    5: (54, "типовая: 3 модуля × 18 мм, ESM2 3P"),
    6: (54, "типовая: 3 модуля × 18 мм, ESM2 3P"),
    7: (18, "типовая: 1 модуль, ESM2 1P"),
    8: (18, "типовая: 1 модуль, NB1 1P"),
    9: (6.2, "оценка: ультратонкое реле PG2RV"),
    10: (0, "перемычка на клеммной полосе реле (ширина в поз. 9)"),
    11: (45, "оценка: коммутатор PPS-1G0612"),
    14: (40, "ТЗ: DRC-40B 40 × 90 × 100 мм"),
    15: (70, "оценка: обогреватель 300 Вт с вентилятором"),
    16: (18, "типовая: 1 модуль, термостат"),
}
# на плату (не на рейку)
PLATE = {
    13: (0, "корпус"),
    27: (151, "оценка: АКБ 12 В (длина), 2 шт."),
    28: (0, "держатель, не на рейке"),
}
# дверца: (ширина, высота, источник) — отверстия под операторные элементы
DOOR = {
    17: (40, 40, "оценка: термостат на дверце"),
    18: (22, 22, "Ø22 отверстие"),
    19: (22, 22, "Ø22 отверстие"),
    20: (40, 40, "Ø40 грибовидная кнопка"),
    21: (80, 80, "оценка: выключатель-разъединитель 32 А"),
    22: (120, 120, "оценка: вентилятор 120 мм"),
    23: (125, 125, "ТЗ/каталог: фильтр 125 × 125 мм"),
    24: (22, 22, "Ø22 переключатель"),
    25: (60, 60, "оценка: датчик давления, монтаж на дверце/плате"),
    26: (60, 60, "оценка: розетка RDE4716"),
}


# снаружи шкафа (крыша), в раскладку внутри не входит
OUTSIDE = {12: "козырёк VNK6025 600 × 250 мм — монтаж на крышу, вне шкафа"}


def load_overrides(path: Path | None) -> None:
    if path is None:
        return
    with path.open(encoding="utf-8", newline="") as f:
        for r in csv.DictReader(f):
            WIDTHS[int(r["pos"])] = (
                float(r["width_mm"]),
                r.get("source") or "переопределено",
            )


def rail_layout(rows: dict[int, dict]) -> tuple[list[dict], list[str]]:
    """Расклад по двум рейкам. Возвращает записи и список проблем (переполнение)."""
    rails = {
        "A — силовая часть и защита": [5, 6, 7, 8, 4, 14, 10, 9],
        "B — управление, связь, обогрев": [2, 3, 1, 11, 16, 15],
    }
    records: list[dict] = []
    problems: list[str] = []
    for rail, positions in rails.items():
        x = MARGIN
        for pos in positions:
            r = rows.get(pos)
            if r is None:
                continue
            count = round(r["qty_total"] / 36)
            width, src = WIDTHS[pos]
            used = width * count + (GAP if width else 0)
            records.append(
                {
                    "zone": "рейка",
                    "rail": rail,
                    "pos": pos,
                    "article": r["article"],
                    "name": r["name"],
                    "count": count,
                    "x_from": x,
                    "x_to": round(x + width * count, 1),
                    "width_mm": width,
                    "source": src,
                }
            )
            x += used
        if x - MARGIN > RAIL_LEN:
            problems.append(f"{rail}: {round(x - MARGIN)} мм > {RAIL_LEN} мм")
    return records, problems


def plate_layout(rows: dict[int, dict]) -> list[dict]:
    out = []
    x = MARGIN
    for pos, (width, src) in PLATE.items():
        r = rows.get(pos)
        if r is None:
            continue
        count = round(r["qty_total"] / 36)
        out.append(
            {
                "zone": "плата",
                "rail": "вне реек",
                "pos": pos,
                "article": r["article"],
                "name": r["name"],
                "count": count,
                "x_from": x,
                "x_to": round(x + width * count, 1) if width else x,
                "width_mm": width,
                "source": src,
            }
        )
        if width:
            x += width * count + GAP
    return out


def door_layout(rows: dict[int, dict]) -> list[dict]:
    out = []
    x, y = MARGIN, MARGIN
    row_h = 0
    for pos, (w, h, src) in DOOR.items():
        r = rows.get(pos)
        if r is None:
            continue
        count = round(r["qty_total"] / 36)
        if x + w > CAB_W - MARGIN:
            x = MARGIN
            y += row_h + GAP
            row_h = 0
        out.append(
            {
                "zone": "дверца",
                "rail": "дверца",
                "pos": pos,
                "article": r["article"],
                "name": r["name"],
                "count": count,
                "x_from": x,
                "x_to": x + w,
                "y_from": y,
                "y_to": y + h,
                "width_mm": w,
                "source": src,
            }
        )
        x += w + GAP
        row_h = max(row_h, h)
    return out


def layout(rows_list: list[dict]) -> tuple[list[dict], list[str]]:
    rows = {r["pos"]: r for r in rows_list}
    rail, problems = rail_layout(rows)
    recs = rail + plate_layout(rows) + door_layout(rows)
    return recs, problems


def draw(recs: list[dict], path: Path) -> None:
    """Два вида в масштабе 1:1 (1 px = 1 мм): рейки и плата; дверца справа; легенда."""
    from PIL import Image, ImageDraw, ImageFont

    pad = 60
    panel_gap = 80
    frame_w = CAB_W
    frame_h = CAB_H
    dx = pad + frame_w + panel_gap  # левый угол панели дверцы
    legend_x = dx + frame_w + panel_gap
    W = legend_x + 420
    H = frame_h + 2 * pad + 40
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    try:
        f = ImageFont.truetype("DejaVuSans.ttf", 12)
        t = ImageFont.truetype("DejaVuSans-Bold.ttf", 15)
    except OSError:
        f = t = ImageFont.load_default()
    colors = {"A": "#ffe9b3", "B": "#cfe6ff", "п": "#e4f5e0", "д": "#f3e3ff"}

    # вид 1: корпус, монтажная плата, рейки
    d.text((pad, 14), "Вид с открытой дверцы, 1:1, 600 × 600 мм", fill="black", font=t)
    d.rectangle([pad, pad, pad + frame_w, pad + frame_h], outline="black", width=3)
    d.rectangle(
        [pad + MARGIN, pad + MARGIN, pad + CAB_W - MARGIN, pad + CAB_H - MARGIN],
        outline="#888",
    )
    rail_y = {"A": 120, "B": 260}
    for key, y in rail_y.items():
        d.rectangle(
            [pad + MARGIN, pad + y, pad + CAB_W - MARGIN, pad + y + 35],
            outline="#555",
            fill="#dddddd",
        )
        d.text(
            (pad + MARGIN, pad + y - 16),
            f"Рейка {key} (TH35), 500 мм",
            fill="black",
            font=f,
        )
    for r in recs:
        if r["zone"] == "рейка":
            key = "A" if r["rail"].startswith("A") else "B"
            y = rail_y[key]
            w = max(r["x_to"] - r["x_from"], 4)
            x = pad + r["x_from"]
            d.rectangle(
                [x, pad + y + 3, x + w, pad + y + 32], outline="black", fill=colors[key]
            )
            d.text((x + 1, pad + y + 8), str(r["pos"]), fill="black", font=f)
        elif r["zone"] == "плата" and r["width_mm"]:
            w = r["x_to"] - r["x_from"]
            x = pad + r["x_from"]
            d.rectangle(
                [x, pad + 400, x + w, pad + 440], outline="black", fill=colors["п"]
            )
            d.text((x + 2, pad + 410), f"{r['pos']}×{r['count']}", fill="black", font=f)

    # вид 2: дверца
    d.text((dx, 14), "Дверца (изнутри), 600 × 600 мм", fill="black", font=t)
    d.rectangle([dx, pad, dx + frame_w, pad + frame_h], outline="black", width=3)
    for r in recs:
        if r["zone"] != "дверца":
            continue
        x0 = dx + r["x_from"]
        y0 = pad + r["y_from"]
        d.rectangle(
            [x0, y0, dx + r["x_to"], pad + r["y_to"]], outline="black", fill=colors["д"]
        )
        d.text((x0 + 2, y0 + 2), str(r["pos"]), fill="black", font=f)

    # легенда
    d.text((legend_x, 14), "Пояснения", fill="black", font=t)
    y = pad
    for r in recs:
        d.text(
            (legend_x, y),
            f"{r['pos']}  {r['zone']}  {r['count']} шт.  {r['width_mm']} мм",
            fill="black",
            font=f,
        )
        y += 16
    d.text((legend_x, y + 10), "Козырёк 12 — снаружи, на крыше.", fill="black", font=f)
    img.save(path)


def write_csv(recs: list[dict], path: Path) -> None:
    with path.open("w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(
            [
                "zone",
                "rail",
                "pos",
                "article",
                "name",
                "count",
                "x_from_mm",
                "x_to_mm",
                "y_from_mm",
                "y_to_mm",
                "width_mm",
                "source",
            ]
        )
        for r in recs:
            w.writerow(
                [
                    r["zone"],
                    r["rail"],
                    r["pos"],
                    r["article"],
                    r["name"],
                    r["count"],
                    r["x_from"],
                    r["x_to"],
                    r.get("y_from", ""),
                    r.get("y_to", ""),
                    r["width_mm"],
                    r["source"],
                ]
            )


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    ap.add_argument("--csv", type=Path, required=True)
    ap.add_argument("--out", type=Path, required=True)
    ap.add_argument("--widths", type=Path, default=None)
    args = ap.parse_args(argv)
    load_overrides(args.widths)
    with args.csv.open(encoding="utf-8", newline="") as f:
        rows = []
        for r in csv.DictReader(f):
            r["pos"] = int(r["pos"])
            r["qty_total"] = float(r["qty_total"])
            rows.append(r)
    recs, problems = layout(rows)
    args.out.mkdir(parents=True, exist_ok=True)
    write_csv(recs, args.out / "placement.csv")
    draw(recs, args.out / "bu-placement.png")
    if problems:
        print("НЕ ВЛЕЗАЕТ: " + "; ".join(problems))
        return 1
    print(
        f"written {args.out}: записей {len(recs)}; рейки и плата укладываются в 600 × 600 мм"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
