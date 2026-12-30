#!/usr/bin/env python3
"""Единый конвейер для любого ТЗ: спецификация + описание проекта → Excel, схема, раскладка, Word, manifest.

Код один на все ТЗ. Что различается между ТЗ, лежит в данных, а не в коде:
  input/<ТЗ>/spec.csv   — спецификация: pos, name, article, qty_total, unit, qty_<партия>...
  input/<ТЗ>/job.json   — описание проекта (см. ниже): шкаф, партии, рейки, плата, дверца,
                          ширины модулей, блок-схема.

Запуск:
    python3 tools/tz_build.py --job input/<ТЗ>/job.json --out build/<ТЗ>
    (необязательно: --csv другой_файл.csv; --pdf input/<ТЗ>.pdf --allow «заказчик» «объект»)

Выход в --out:
    spec.xlsx      — «Спецификация» (все позиции), «Шкафы», «Раскладка», «Кабели»;
    scheme.svg     — блок-схема одной единицы из спецификации (основная);
    scheme.png     — та же схема растром для Word;
    placement.png  — раскладка в масштабе 1:1 (рейки, плата, дверца);
    placement.csv  — те же координаты в таблице;
    placement.json — та же раскладка для вкладки «Шкаф БУ» в index.html;
    spec.docx      — схема, раскладка и спецификация;
    manifest.json  — файлы с SHA-256, предупреждения, итоговые числа.

Коды возврата: 0 — готово; 2 — неверные входные данные; 3 — утечка из ТЗ (--pdf);
4 — раскладка не влезает в шкаф. Предупреждения (ширина по умолчанию, позиция не
размещена, дробное количество) не останавливают сборку, но попадают в manifest и Word.

Описание проекта, job.json (поля):
  code, title                 — код и название документа;
  notes                       — список строк, выводятся в Word;
  spec                        — путь к spec.csv (относительно job.json);
  units                       — {"name": "БУ", "batches": [{"id": "K1", "count": 16}, ...]};
                                количество единиц = сумма count; в CSV колонка qty_<id>;
  enclosure                   — {"name", "w", "h", "d", "margin"} в мм;
  rails                       — [{"name": "...", "items": [поз., ...]}] — рейки TH35 сверху вниз;
  rail_gap_mm                 — зазор между модулями на рейке (по умолчанию 2);
  default_width_mm            — ширина модуля, если в widths не задана (по умолчанию 18);
  widths                      — {"поз": {"mm": ширина на 1 шт., "src": "источник"}};
  plate                       — {"items": [поз., ...]} — на монтажной плате вне реек;
  door                        — {"поз": {"w", "h", "src"}} — отверстия на дверце (порядок важен);
  outside                     — {"поз": "пояснение"} — вне шкафа, в раскладку не входит;
  cable_units                 — единицы измерения, для которых нет штук «на 1 единицу» (например, "м");
  blocks                      — [{"title", "pos": [...], "note", "fill", "col", "row"}] — схема;
  links                       — [[индекс_из, индекс_в, "подпись"]] — только горизонтально или
                                вертикально (блоки в одной строке или колонке).
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import sys
from pathlib import Path
from xml.sax.saxutils import escape

EXIT_OK, EXIT_BAD, EXIT_LEAK, EXIT_FIT = 0, 2, 3, 4
RAIL_H = 35  # высота рейки TH35 на чертеже, мм
RAIL_TOP = 120  # первая рейка от верха корпуса, мм
RAIL_PITCH_MAX = 140
PLATE_TOP_GAP = 100  # от последней рейки до платы, мм
PALETTE = ["#ffe9b3", "#cfe6ff", "#e4f5e0", "#f3e3ff"]
BOX_W, BOX_H = 340, 120
COL_STEP, ROW_STEP = 420, 170
BLOCK_X0, BLOCK_Y0 = 60, 130
BLOCK_FILL = "#eef4ff"


class JobError(Exception):
    """Ошибка во входных данных (job.json или spec.csv)."""


# ---------------------------------------------------------------- загрузка данных


def load_job(path: Path) -> dict:
    try:
        job = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as err:
        raise JobError(f"job.json не читается: {err}") from err
    for key in ("code", "title", "spec", "units", "enclosure", "rails", "blocks"):
        if key not in job:
            raise JobError(f"в job.json нет поля «{key}»")
    batches = job["units"].get("batches") or []
    if not batches:
        raise JobError("units.batches пуст")
    ids = [b["id"] for b in batches]
    if len(set(ids)) != len(ids):
        raise JobError("идентификаторы партий повторяются")
    enc = job["enclosure"]
    for key in ("w", "h", "d", "margin"):
        if key not in enc:
            raise JobError(f"enclosure.{key} не задан")
    job["_base"] = path.resolve().parent
    return job


def batch_ids(job: dict) -> list[str]:
    return [b["id"] for b in job["units"]["batches"]]


def units_total(job: dict) -> int:
    return sum(int(b["count"]) for b in job["units"]["batches"])


def unit_name(job: dict) -> str:
    return job["units"].get("name", "шт.")


def load_spec(path: Path, ids: list[str]) -> list[dict]:
    with path.open(encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        need = {"pos", "name", "article", "qty_total", "unit"} | {
            f"qty_{b}" for b in ids
        }
        missing = need - set(reader.fieldnames or [])
        if missing:
            raise JobError(f"в спецификации нет колонок: {sorted(missing)}")
        rows: list[dict] = []
        seen: set[int] = set()
        for line_no, r in enumerate(reader, start=2):
            try:
                row = {
                    "pos": int(r["pos"]),
                    "name": r["name"],
                    "article": r["article"],
                    "unit": r["unit"],
                    "qty_total": float(r["qty_total"]),
                    "batches": {b: float(r[f"qty_{b}"]) for b in ids},
                }
            except ValueError as err:
                raise JobError(f"строка {line_no} спецификации: {err}") from err
            if row["pos"] in seen:
                raise JobError(f"позиция {row['pos']} повторяется")
            seen.add(row["pos"])
            s = sum(row["batches"].values())
            if abs(s - row["qty_total"]) > 0.05:
                raise JobError(
                    f"позиция {row['pos']}: партии {s:g} ≠ всего {row['qty_total']:g}"
                )
            rows.append(row)
    return rows


def per_unit(row: dict, total: int) -> float:
    return row["qty_total"] / total


def cabinet_ids(job: dict) -> list[tuple[str, str]]:
    out = []
    for b in job["units"]["batches"]:
        for i in range(1, int(b["count"]) + 1):
            out.append((f"{b['id']}-{i:02d}", b["id"]))
    return out


# ---------------------------------------------------------------- раскладка


def width_of(job: dict, pos: int, warnings: list[str]) -> tuple[float, str]:
    w = job.get("widths", {}).get(str(pos))
    if w is None:
        default = float(job.get("default_width_mm", 18))
        warnings.append(
            f"поз. {pos}: ширина не задана, взято {default:g} мм по умолчанию"
        )
        return default, "по умолчанию (ширина не задана), уточнить"
    return float(w["mm"]), w.get("src", "задано в job.json")


def count_of(row: dict, total: int, warnings: list[str]) -> int:
    v = per_unit(row, total)
    n = round(v)
    if abs(v - n) > 0.01:
        warnings.append(
            f"поз. {row['pos']}: {v:.2f} на 1 единицу, в раскладку взято {n}"
        )
    return n


def rail_layout(job: dict, rows: dict[int, dict], total: int, warnings: list[str]):
    enc = job["enclosure"]
    m = enc["margin"]
    gap = job.get("rail_gap_mm", 2)
    rail_len = enc["w"] - 2 * m
    recs: list[dict] = []
    problems: list[str] = []
    rails = job["rails"]
    n = len(rails)
    pitch = min(RAIL_PITCH_MAX, (enc["h"] - m - RAIL_TOP - RAIL_H) / max(1, n - 1))
    rail_ys = [RAIL_TOP + i * pitch for i in range(n)]
    if n and rail_ys[-1] + RAIL_H > enc["h"] - m:
        problems.append(f"{n} рейк не помещаются по высоте {enc['h']} мм")
    for idx, rail in enumerate(rails):
        x = m
        for pos in rail["items"]:
            r = rows.get(pos)
            if r is None:
                warnings.append(
                    f"поз. {pos} указана на рейке «{rail['name']}», но её нет в спецификации"
                )
                continue
            count = count_of(r, total, warnings)
            if count == 0:
                continue
            width, src = width_of(job, pos, warnings)
            recs.append(
                {
                    "zone": "рейка",
                    "rail": rail["name"],
                    "rail_idx": idx,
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
            x += width * count + (gap if width else 0)
        if x - m > rail_len:
            problems.append(f"«{rail['name']}»: {round(x - m)} мм > {rail_len} мм")
    return recs, problems, rail_ys


def plate_layout(
    job: dict, rows: dict[int, dict], total: int, plate_y: float, warnings: list[str]
):
    enc = job["enclosure"]
    m = enc["margin"]
    gap = job.get("rail_gap_mm", 2)
    out: list[dict] = []
    x = m
    for pos in job.get("plate", {}).get("items", []):
        r = rows.get(pos)
        if r is None:
            warnings.append(f"поз. {pos} указана на плате, но её нет в спецификации")
            continue
        count = count_of(r, total, warnings)
        width, src = width_of(job, pos, warnings)
        out.append(
            {
                "zone": "плата",
                "rail": "вне реек",
                "rail_idx": None,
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
            x += width * count + gap
    return out


def door_layout(
    job: dict,
    rows: dict[int, dict],
    total: int,
    warnings: list[str],
    problems: list[str],
):
    enc = job["enclosure"]
    m = enc["margin"]
    gap = job.get("rail_gap_mm", 2)
    out: list[dict] = []
    x, y, row_h = m, m, 0
    for key, spec in job.get("door", {}).items():
        pos = int(key)
        r = rows.get(pos)
        if r is None:
            warnings.append(f"поз. {pos} указана на дверце, но её нет в спецификации")
            continue
        count = count_of(r, total, warnings)
        w, h = float(spec["w"]), float(spec["h"])
        if x + w > enc["w"] - m:
            x, y, row_h = m, y + row_h + gap, 0
        if y + h > enc["h"] - m:
            problems.append(f"дверца: поз. {pos} не влезает по высоте")
        out.append(
            {
                "zone": "дверца",
                "rail": "дверца",
                "rail_idx": None,
                "pos": pos,
                "article": r["article"],
                "name": r["name"],
                "count": count,
                "x_from": x,
                "x_to": x + w,
                "y_from": y,
                "y_to": y + h,
                "width_mm": w,
                "source": spec.get("src", "задано в job.json"),
            }
        )
        x += w + gap
        row_h = max(row_h, h)
    return out


def layout(job: dict, rows_list: list[dict], warnings: list[str]):
    """Раскладка в мм. Возвращает (записи, проблемы, rail_ys, plate_y)."""
    enc = job["enclosure"]
    m = enc["margin"]
    total = units_total(job)
    rows = {r["pos"]: r for r in rows_list}
    rail, problems, rail_ys = rail_layout(job, rows, total, warnings)
    plate_y = (rail_ys[-1] + RAIL_H + PLATE_TOP_GAP) if rail_ys else RAIL_TOP
    plate = plate_layout(job, rows, total, plate_y, warnings)
    if plate and plate_y + 40 > enc["h"] - m:
        problems.append(f"плата: y={plate_y:g} мм не влезает в корпус")
    door = door_layout(job, rows, total, warnings, problems)
    return rail + plate + door, problems, rail_ys, plate_y


def unplaced(job: dict, rows_list: list[dict], recs: list[dict]) -> list[int]:
    """Позиции спецификации, не попавшие ни в раскладку, ни на схему, ни в «вне шкафа»."""
    placed = {r["pos"] for r in recs}
    placed |= {int(k) for k in job.get("outside", {})}
    in_blocks = {p for b in job["blocks"] for p in b.get("pos", [])}
    cables = {r["pos"] for r in rows_list if r["unit"] in job.get("cable_units", [])}
    return sorted(
        r["pos"] for r in rows_list if r["pos"] not in placed | in_blocks | cables
    )


# ---------------------------------------------------------------- рисование раскладки


def draw_placement(
    job: dict, recs: list[dict], rail_ys: list[float], plate_y: float, path: Path
) -> None:
    """Два вида в масштабе 1:1 (1 px = 1 мм): рейки и плата; дверца справа; легенда."""
    from PIL import Image, ImageDraw, ImageFont

    enc = job["enclosure"]
    W_c, H_c, m = enc["w"], enc["h"], enc["margin"]
    rail_len = W_c - 2 * m
    pad, panel_gap = 60, 80
    dx = pad + W_c + panel_gap
    legend_x = dx + W_c + panel_gap
    img_w = legend_x + 600
    img_h = H_c + 2 * pad + 40
    img = Image.new("RGB", (img_w, img_h), "white")
    d = ImageDraw.Draw(img)
    try:
        f = ImageFont.truetype("DejaVuSans.ttf", 12)
        t = ImageFont.truetype("DejaVuSans-Bold.ttf", 15)
    except OSError:
        f = t = ImageFont.load_default()

    d.text(
        (pad, 14), f"Вид с открытой дверцы, 1:1, {W_c} × {H_c} мм", fill="black", font=t
    )
    d.rectangle([pad, pad, pad + W_c, pad + H_c], outline="black", width=3)
    d.rectangle([pad + m, pad + m, pad + W_c - m, pad + H_c - m], outline="#888")
    for i, (rail, y) in enumerate(zip(job["rails"], rail_ys)):
        color = PALETTE[i % len(PALETTE)]
        d.rectangle(
            [pad + m, pad + y, pad + W_c - m, pad + y + RAIL_H],
            outline="#555",
            fill="#dddddd",
        )
        d.text(
            (pad + m, pad + y - 16),
            f"{rail['name']}, {rail_len} мм",
            fill="black",
            font=f,
        )
        for r in recs:
            if r["zone"] == "рейка" and r["rail_idx"] == i:
                w = max(r["x_to"] - r["x_from"], 4)
                x = pad + r["x_from"]
                d.rectangle(
                    [x, pad + y + 3, x + w, pad + y + RAIL_H - 3],
                    outline="black",
                    fill=color,
                )
                d.text((x + 1, pad + y + 8), str(r["pos"]), fill="black", font=f)
    for r in recs:
        if r["zone"] == "плата" and r["width_mm"]:
            w = r["x_to"] - r["x_from"]
            x = pad + r["x_from"]
            d.rectangle(
                [x, pad + plate_y, x + w, pad + plate_y + 40],
                outline="black",
                fill="#e4f5e0",
            )
            d.text(
                (x + 2, pad + plate_y + 10),
                f"{r['pos']}×{r['count']}",
                fill="black",
                font=f,
            )

    d.text((dx, 14), f"Дверца (изнутри), {W_c} × {H_c} мм", fill="black", font=t)
    d.rectangle([dx, pad, dx + W_c, pad + H_c], outline="black", width=3)
    for r in recs:
        if r["zone"] != "дверца":
            continue
        x0, y0 = dx + r["x_from"], pad + r["y_from"]
        d.rectangle(
            [x0, y0, dx + r["x_to"], pad + r["y_to"]], outline="black", fill="#f3e3ff"
        )
        d.text((x0 + 2, y0 + 2), str(r["pos"]), fill="black", font=f)

    d.text((legend_x, 14), "Пояснения", fill="black", font=t)
    y = pad
    for r in recs:
        d.text(
            (legend_x, y),
            f"{r['pos']}  {r['zone']}  {r['count']} шт.  {r['width_mm']:g} мм",
            fill="black",
            font=f,
        )
        y += 16
    for pos, note in job.get("outside", {}).items():
        d.text((legend_x, y + 10), f"{pos} — {note}", fill="black", font=f)
        y += 16
    img.save(path)


PLACEMENT_JSON_FIELDS = (
    "zone",
    "rail_idx",
    "pos",
    "article",
    "name",
    "count",
    "x_from",
    "x_to",
    "y_from",
    "y_to",
    "width_mm",
    "source",
)


def write_placement_json(
    job: dict, recs: list[dict], rail_ys: list[float], plate_y: float, path: Path
) -> None:
    """Раскладка для просмотра в index.html (вкладка «Шкаф БУ»): формат bu-placement, версия 1."""
    enc = job["enclosure"]
    data = {
        "format": "bu-placement",
        "version": 1,
        "title": job["title"],
        "cabinet": {
            "w": enc["w"],
            "h": enc["h"],
            "d": enc["d"],
            "margin": enc["margin"],
        },
        "rails": [{"name": r["name"], "y": y} for r, y in zip(job["rails"], rail_ys)],
        "plate_y": plate_y,
        "items": [{k: r.get(k) for k in PLACEMENT_JSON_FIELDS} for r in recs],
        "outside": job.get("outside", {}),
    }
    path.write_text(
        json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )


def write_placement_csv(recs: list[dict], path: Path) -> None:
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


# ---------------------------------------------------------------- схема (SVG и PNG)


def scheme_geometry(job: dict, rows_list: list[dict]):
    """Блоки схемы с координатами. Проверяет, что связи горизонтальные или вертикальные."""
    by_pos = {r["pos"]: r for r in rows_list}
    total = units_total(job)
    boxes = []
    warns: list[str] = []
    for b in job["blocks"]:
        lines = [b["title"]]
        pos = b.get("pos", [])
        if pos:
            items = []
            for p in pos:
                if p not in by_pos:
                    raise JobError(f"блок «{b['title']}»: поз. {p} нет в спецификации")
                q = per_unit(by_pos[p], total)
                items.append(f"{p}×{_fmt(q)}")
            for i in range(0, len(items), 4):
                lines.append(("поз. " if i == 0 else "") + ", ".join(items[i : i + 4]))
        if b.get("note"):
            lines.append(b["note"])
        boxes.append(
            {
                "col": b["col"],
                "row": b["row"],
                "x": BLOCK_X0 + b["col"] * COL_STEP,
                "y": BLOCK_Y0 + b["row"] * ROW_STEP,
                "w": BOX_W,
                "h": BOX_H,
                "fill": b.get("fill", BLOCK_FILL),
                "lines": lines,
            }
        )
    links = []
    for a, bb, label in job.get("links", []):
        A, B = boxes[a], boxes[bb]
        if A["col"] != B["col"] and A["row"] != B["row"]:
            raise JobError(
                f"связь {a}→{bb}: блоки не в одной строке и не в одной колонке"
            )
        links.append((a, bb, label))
        # промежуточные блоки на той же линии — предупреждение, не ошибка
        for k, C in enumerate(boxes):
            if k in (a, bb):
                continue
            if A["col"] == B["col"] == C["col"] and min(A["row"], B["row"]) < C[
                "row"
            ] < max(A["row"], B["row"]):
                warns.append(f"связь {a}→{bb} проходит через блок {k}")
            if A["row"] == B["row"] == C["row"] and min(A["col"], B["col"]) < C[
                "col"
            ] < max(A["col"], B["col"]):
                warns.append(f"связь {a}→{bb} проходит через блок {k}")
    cols = max(b["col"] for b in boxes) + 1
    rows_n = max(b["row"] for b in boxes) + 1
    return boxes, links, cols, rows_n, warns


def _fmt(q: float) -> str:
    return str(int(q)) if float(q).is_integer() else f"{q:g}"


def _center_edge(a: dict, b: dict, start: bool) -> tuple[int, int]:
    box, other = (a, b) if start else (b, a)
    cx, cy = box["x"] + box["w"] // 2, box["y"] + box["h"] // 2
    ox, oy = other["x"] + other["w"] // 2, other["y"] + other["h"] // 2
    if abs(ox - cx) >= abs(oy - cy):
        return (box["x"] + box["w"] if ox > cx else box["x"]), cy
    return cx, (box["y"] + box["h"] if oy > cy else box["y"])


def _canvas(cols: int, rows_n: int) -> tuple[int, int, int]:
    footer_y = BLOCK_Y0 + (rows_n - 1) * ROW_STEP + BOX_H + 50
    W = max(1720, BLOCK_X0 + (cols - 1) * COL_STEP + BOX_W + 60)
    return W, footer_y + 130, footer_y


def write_scheme_svg(job: dict, rows_list: list[dict], path: Path) -> None:
    boxes, links, cols, rows_n, _ = scheme_geometry(job, rows_list)
    W, H, fy = _canvas(cols, rows_n)
    unit = unit_name(job)
    total = units_total(job)
    parts = [
        (
            f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" '
            f'viewBox="0 0 {W} {H}" font-family="DejaVu Sans, Arial, sans-serif">'
        ),
        f'<rect x="0" y="0" width="{W}" height="{H}" fill="white"/>',
        f'<rect x="40" y="40" width="{W - 80}" height="{H - 80}" fill="none" stroke="black" stroke-width="3"/>',
        '<text x="60" y="90" font-size="24" font-weight="bold">'
        + escape(job["title"])
        + "</text>",
        '<text x="60" y="116" font-size="15">'
        + escape(
            f"Блок-схема одной единицы ({unit}) из спецификации. Предложение, не чертёж."
        )
        + "</text>",
    ]
    for a, b, label in links:
        x1, y1 = _center_edge(boxes[a], boxes[b], True)
        x2, y2 = _center_edge(boxes[a], boxes[b], False)
        parts.append(
            f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="black" stroke-width="2"/>'
        )
        if label:
            parts.append(
                f'<text x="{(x1 + x2) // 2 + 6}" y="{(y1 + y2) // 2 - 6}" font-size="15" fill="#333">'
                f"{escape(label)}</text>"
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
    for i, note in enumerate(job.get("notes", [])[:2]):
        parts.append(
            f'<text x="60" y="{fy + i * 28}" font-size="15">{escape(note)}</text>'
        )
    total_line = f"Всего единиц: {total}. Количества — на одну единицу."
    parts.append(
        f'<text x="60" y="{fy + 56}" font-size="15">' + escape(total_line) + "</text>"
    )
    parts.append("</svg>")
    path.write_text("\n".join(parts) + "\n", encoding="utf-8")


def write_scheme_png(job: dict, rows_list: list[dict], path: Path) -> None:
    from PIL import Image, ImageDraw, ImageFont

    boxes, links, cols, rows_n, _ = scheme_geometry(job, rows_list)
    W, H, fy = _canvas(cols, rows_n)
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
        job["title"],
        fill="black",
        font=title,
    )
    d.text(
        (60, 100),
        f"Блок-схема одной единицы ({unit_name(job)}) из спецификации. Предложение, не чертёж.",
        fill="black",
        font=small,
    )
    for a, b, label in links:
        x1, y1 = _center_edge(boxes[a], boxes[b], True)
        x2, y2 = _center_edge(boxes[a], boxes[b], False)
        d.line([x1, y1, x2, y2], fill="black", width=2)
        if label:
            d.text(
                ((x1 + x2) // 2 + 6, (y1 + y2) // 2 - 22),
                label,
                fill="#333",
                font=small,
            )
    for box in boxes:
        x, y = box["x"], box["y"]
        d.rectangle(
            [x, y, x + box["w"], y + box["h"]],
            outline="black",
            width=2,
            fill=box["fill"],
        )
        for i, line in enumerate(box["lines"]):
            d.text(
                (x + 10, y + 12 + i * 24),
                line,
                fill="black",
                font=bold if i == 0 else small,
            )
    for i, note in enumerate(job.get("notes", [])[:2]):
        d.text((60, fy + i * 28), note, fill="black", font=small)
    d.text(
        (60, fy + 56),
        f"Всего единиц: {units_total(job)}. Количества — на одну единицу.",
        fill="black",
        font=small,
    )
    img.save(path)


# ---------------------------------------------------------------- Excel и Word


def write_xlsx(job: dict, rows_list: list[dict], recs: list[dict], path: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font

    total = units_total(job)
    uname = unit_name(job)
    cable = set(job.get("cable_units", []))
    wb = Workbook()
    ws = wb.active
    ws.title = "Спецификация"
    head = ["Поз.", "Наименование", "Артикул", "Всего", "Ед."]
    head += [f"{b['id']} ({b['count']} {uname})" for b in job["units"]["batches"]]
    head += [f"На 1 {uname}"]
    ws.append(head)
    for r in rows_list:
        per = "" if r["unit"] in cable else round(per_unit(r, total), 2)
        ws.append(
            [r["pos"], r["name"], r["article"], r["qty_total"], r["unit"]]
            + [r["batches"][b["id"]] for b in job["units"]["batches"]]
            + [per]
        )
    for c in ws[1]:
        c.font = Font(bold=True)

    ws2 = wb.create_sheet("Шкафы")
    ws2.append([f"Код {uname}", "Партия"])
    for cid, batch in cabinet_ids(job):
        ws2.append([cid, batch])

    ws3 = wb.create_sheet("Раскладка")
    ws3.append(
        [
            "Зона",
            "Рейка / место",
            "Поз.",
            "Артикул",
            "Наименование",
            f"Шт. на 1 {uname}",
            "x от, мм",
            "x до, мм",
            "y от, мм",
            "y до, мм",
            "Ширина ед., мм",
            "Источник размера",
        ]
    )
    for r in recs:
        ws3.append(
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

    ws4 = wb.create_sheet("Кабели")
    ws4.append(
        ["Поз.", "Наименование", "Всего", "Ед."]
        + [b["id"] for b in job["units"]["batches"]]
    )
    for r in rows_list:
        if r["unit"] in cable:
            ws4.append(
                [r["pos"], r["name"], r["qty_total"], r["unit"]]
                + [r["batches"][b["id"]] for b in job["units"]["batches"]]
            )

    for sheet in wb.worksheets:
        for col in sheet.columns:
            width = max(len(str(c.value or "")) for c in col)
            sheet.column_dimensions[col[0].column_letter].width = min(
                max(10, width + 2), 70
            )
    wb.save(path)


def write_docx(
    job: dict,
    rows_list: list[dict],
    recs: list[dict],
    scheme_png: Path,
    placement_png: Path,
    path: Path,
    warnings: list[str],
) -> None:
    from docx import Document
    from docx.shared import Cm

    total = units_total(job)
    uname = unit_name(job)
    enc = job["enclosure"]
    doc = Document()
    doc.add_heading(f"{job['title']} — {total} шт. ({uname})", level=1)
    for note in job.get("notes", []):
        doc.add_paragraph(note)
    doc.add_heading(f"1. Схема одной единицы ({uname})", level=2)
    doc.add_picture(str(scheme_png), width=Cm(16))

    doc.add_heading(
        f"2. Раскладка модулей в корпусе {enc.get('name', '')} {enc['w']} × {enc['h']} × {enc['d']} мм (на 1 {uname})",
        level=2,
    )
    doc.add_paragraph(
        "Рейки TH35; поля " + f"{enc['margin']} мм. Ширины модулей — из job.json; "
        "если ширина не задана, взято значение по умолчанию (см. колонку «Источник размера» в Excel)."
    )
    doc.add_picture(str(placement_png), width=Cm(16))
    t = doc.add_table(rows=1, cols=6)
    t.style = "Table Grid"
    for c, txt in zip(
        t.rows[0].cells,
        ["Зона", "Поз.", "Артикул", "Наименование", "Шт.", "Положение, мм"],
    ):
        c.text = txt
    for r in recs:
        pos_txt = f"x {r['x_from']:g}–{r['x_to']:g}"
        if r["zone"] == "дверца":
            pos_txt += f", y {r['y_from']:g}–{r['y_to']:g}"
        cells = t.add_row().cells
        for c, txt in zip(
            cells,
            [
                r["zone"],
                str(r["pos"]),
                r["article"],
                r["name"],
                str(r["count"]),
                pos_txt,
            ],
        ):
            c.text = txt

    doc.add_heading("3. Спецификация (все позиции)", level=2)
    batch_ids_ = batch_ids(job)
    t2 = doc.add_table(rows=1, cols=5 + len(batch_ids_))
    t2.style = "Table Grid"
    heads = ["Поз.", "Наименование", "Артикул", "Всего", "Ед."] + batch_ids_
    for c, txt in zip(t2.rows[0].cells, heads):
        c.text = txt
    for r in rows_list:
        vals = [
            str(r["pos"]),
            r["name"],
            r["article"],
            f"{r['qty_total']:g}",
            r["unit"],
        ]
        vals += [f"{r['batches'][b]:g}" for b in batch_ids_]
        for c, txt in zip(t2.add_row().cells, vals):
            c.text = txt

    if warnings:
        doc.add_heading("4. Предупреждения", level=2)
        for w in warnings:
            doc.add_paragraph(w, style="List Bullet")
    doc.save(path)


# ---------------------------------------------------------------- сборка


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def build(
    job_path: Path,
    out: Path,
    csv_override: Path | None = None,
    pdf: Path | None = None,
    allow: list[str] | None = None,
) -> int:
    # Зависимости (.venv): openpyxl/python-docx. Если отсутствуют — пропускать
    # честно, как в export_spec_excel / pipeline, а не падать с FAIL.
    missing = []
    for mod in ("openpyxl", "docx"):
        try:
            __import__(mod)
        except ModuleNotFoundError:
            missing.append(mod)
    if missing:
        print(
            "SKIP tz_build: нет " + ", ".join(missing) + " (нужен .venv по AGENTS)",
            file=sys.stderr,
        )
        return EXIT_OK
    try:
        job = load_job(job_path)
        spec_path = csv_override or (job["_base"] / job["spec"])
        if not spec_path.is_file():
            raise JobError(f"нет спецификации: {spec_path}")
        rows_list = load_spec(spec_path, batch_ids(job))
    except JobError as err:
        print(f"ошибка входных данных: {err}", file=sys.stderr)
        return EXIT_BAD

    warnings: list[str] = []
    recs, problems, rail_ys, plate_y = layout(job, rows_list, warnings)
    if problems:
        print("раскладка не влезает: " + "; ".join(problems), file=sys.stderr)
        return EXIT_FIT
    try:
        warnings += scheme_geometry(job, rows_list)[
            4
        ]  # проверка схемы до записи файлов
    except JobError as err:
        print(f"ошибка схемы: {err}", file=sys.stderr)
        return EXIT_BAD
    not_placed = unplaced(job, rows_list, recs)
    if not_placed:
        warnings.append(
            "не размещено ни в шкафу, ни на схеме: " + ", ".join(map(str, not_placed))
        )

    out.mkdir(parents=True, exist_ok=True)
    write_xlsx(job, rows_list, recs, out / "spec.xlsx")
    write_scheme_svg(job, rows_list, out / "scheme.svg")
    write_scheme_png(job, rows_list, out / "scheme.png")
    draw_placement(job, recs, rail_ys, plate_y, out / "placement.png")
    write_placement_csv(recs, out / "placement.csv")
    write_placement_json(job, recs, rail_ys, plate_y, out / "placement.json")
    write_docx(
        job,
        rows_list,
        recs,
        out / "scheme.png",
        out / "placement.png",
        out / "spec.docx",
        warnings,
    )

    if pdf is not None:
        import leak_check

        leaks = leak_check.check(pdf, out, allow or [])
        if leaks:
            print("утечка из ТЗ в выходе: " + "; ".join(leaks), file=sys.stderr)
            return EXIT_LEAK

    outputs = [
        {"file": p.name, "bytes": p.stat().st_size, "sha256": sha256(p)}
        for p in sorted(out.iterdir())
        if p.is_file() and p.name != "manifest.json"
    ]
    manifest = {
        "code": job["code"],
        "title": job["title"],
        "units_total": units_total(job),
        "batches": {b["id"]: b["count"] for b in job["units"]["batches"]},
        "inputs": {
            "job": job_path.name,
            "spec": spec_path.name,
            "spec_sha256": sha256(spec_path),
        },
        "outputs": outputs,
        "warnings": warnings,
    }
    (out / "manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(f"готово: {out} — файлов {len(outputs)}, предупреждений {len(warnings)}")
    return EXIT_OK


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    ap.add_argument("--job", type=Path, required=True, help="job.json проекта")
    ap.add_argument("--out", type=Path, required=True, help="папка выхода")
    ap.add_argument(
        "--csv", type=Path, default=None, help="спецификация (вместо поля spec)"
    )
    ap.add_argument("--pdf", type=Path, default=None, help="ТЗ для проверки утечки")
    ap.add_argument(
        "--allow", nargs="*", default=[], help="строки, которые выводить разрешено"
    )
    args = ap.parse_args(argv)
    return build(args.job, args.out, args.csv, args.pdf, args.allow)


if __name__ == "__main__":
    raise SystemExit(main())
