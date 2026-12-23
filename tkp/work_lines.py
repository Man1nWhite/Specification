"""Входы и расчёт пяти строк работ «Сводная спецификация!G21:G25» (T6).

Источник формул: tkp/Gen_TKP.xlsm → «Сводная спецификация»:
  G21 = (G12*90 + G13*225 + G14*33 + G15*33 + G16*22.5)*G18*85*0.45*0.75
  G22 = (G12*90 + G13*225 + G14*33 + G15*33 + G16*22.5)*G18*85*0.55*0.75
  G23 = 2*G10*28000
  G24 = 10*G10*28000*0.75
  G25 = 300000

Ни одна из ячеек G10, G12:G16, G18 не может быть пустой: пустой вход молча
обнуляет 4 из 5 priced работ. Значения приходят из общего файла проекта.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DRIVERS = ("G10", "G12", "G13", "G14", "G15", "G16", "G18")
DRIVER_LABELS = {
    "G10": "Количество шкафов",
    "G12": "Количество сигналов AI",
    "G13": "Количество сигналов AO",
    "G14": "Количество сигналов DI",
    "G15": "Количество сигналов DO",
    "G16": "Количество сигналов цифровых",
    "G18": "Коэффициент за сложность и количество сигналов",
}


def _pv(value: object) -> object:
    if isinstance(value, dict) and {"value", "status", "source"} <= set(value):
        return value["value"]
    return value


def read_work_inputs(project: str | Path | dict) -> dict[str, float]:
    """Прочитать драйверы работ из общего файла проекта и сверить G10 с D21."""
    raw = json.loads(Path(project).read_text(encoding="utf-8")) if isinstance(project, (str, Path)) else project
    tkp = raw["tkp"]
    values: dict[str, float] = {}
    for cell in DRIVERS:
        val = _pv(tkp.get(cell))
        if val is None or val == "":
            raise ValueError(f"Сводная спецификация!{cell} ({DRIVER_LABELS[cell]}) пуста — работы не считаются")
        values[cell] = float(val)
    d21 = sum(g["saved_D21"] for g in raw["placement"]["controller_pairs"].values())
    if int(values["G10"]) != d21:
        raise ValueError(f"G10={values['G10']} != сумма сохранённых D21={d21}")
    return values


def compute_work_lines(values: dict[str, float]) -> dict[str, float]:
    g10, g12, g13, g14, g15, g16, g18 = (values[c] for c in DRIVERS)
    base = (g12 * 90 + g13 * 225 + g14 * 33 + g15 * 33 + g16 * 22.5) * g18
    out = {
        "G21": base * 85 * 0.45 * 0.75,
        "G22": base * 85 * 0.55 * 0.75,
        "G23": 2 * g10 * 28000,
        "G24": 10 * g10 * 28000 * 0.75,
        "G25": 300000.0,
    }
    out["total"] = sum(out.values())
    return out


def check_drivers_documented(values: dict[str, float]) -> None:
    """G16 — все цифровые сигналы по всем 25 шкафам (D4/D5):
    322 интерфейса AF:AJ + 598 вибро по Ethernet; HART 1386 — аналоговый.
    """
    assert values["G16"] == 920.0, "G16 должен быть 920 (322 AF:AJ + 598 вибро по Ethernet, D4/D5)"
    assert values["G12"] == 2257.0 and values["G13"] == 759.0
    assert values["G14"] == 3205.0 and values["G15"] == 1064.0
    assert values["G10"] == 25.0 and values["G18"] == 1.0


def _fmt(v: float) -> str:
    return f"{v:.2f}" if abs(v - round(v)) >= 1e-9 else f"{v:.0f}"


def main(argv: list[str]) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--project", type=Path, default=ROOT / "project" / "anonymised-project.json")
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args(argv)
    values = read_work_inputs(args.project)
    lines = compute_work_lines(values)
    assert round(lines["G21"], 2) == 15361639.88
    assert round(lines["G22"], 2) == 18775337.63
    assert lines["G23"] == 1400000.0 and lines["G24"] == 5250000.0 and lines["G25"] == 300000.0
    assert round(lines["total"], 2) == 41086977.50
    print(
        "WORK-LINES PASS: "
        f"G10={values['G10']:g} G12={values['G12']:g} G13={values['G13']:g} "
        f"G14={values['G14']:g} G15={values['G15']:g} G16={values['G16']:g} G18={values['G18']:g}; "
        "G21..G25 = "
        f"{lines['G21']:.2f} / {lines['G22']:.2f} / {_fmt(lines['G23'])} / "
        f"{lines['G24']:.2f} / {_fmt(lines['G25'])}; total {lines['total']:.2f}"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
