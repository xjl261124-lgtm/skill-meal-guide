#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""核心结算：纯函数，不依赖 openpyxl，方便移植。

食品库用 list[dict] 表示，一行一份：
    {"code": 1, "name": "西麦燕麦片 35g", "kcal": 130.6, ...}
"""
from __future__ import annotations

import json
import math
import re
from dataclasses import dataclass
from typing import Any, Iterable


class FoodNotFound(Exception):
    pass


class FoodAmbiguous(Exception):
    pass


@dataclass
class Item:
    code: int | None
    qty: float
    unit: str | None
    name: str | None = None


CODE_RE = re.compile(r"^\s*(\d+)\s*(?:[*x×]\s*([\d.]+)\s*(g|ml|个|袋|盒|份)?)?\s*$", re.I)
PER100_RE = re.compile(r"每\s*100\s*g", re.I)
PER100ML_RE = re.compile(r"每\s*100\s*ml", re.I)
GRAM_RE = re.compile(r"(\d+(?:\.\d+)?)\s*g", re.I)
ML_RE = re.compile(r"(\d+(?:\.\d+)?)\s*ml", re.I)


def parse_code_string(s: str) -> list[Item]:
    """解析 `1*35g+2*1+10` 这类编号串。"""
    items: list[Item] = []
    for part in re.split(r"[+＋]", s):
        if not part.strip():
            continue
        m = CODE_RE.match(part)
        if not m:
            raise ValueError(f"无法解析编号项：{part!r}")
        code = int(m.group(1))
        qty = float(m.group(2)) if m.group(2) else 1.0
        unit = m.group(3)
        items.append(Item(code=code, qty=qty, unit=unit))
    return items


def _norm(s: str) -> str:
    s = s.replace("（", "(").replace("）", ")")
    s = re.sub(r"\s+", "", s)
    return s.lower()


def _single_serving_grams(name: str) -> float | None:
    """从名称里解析单份克数：`35g`、`150g每个`。"""
    if PER100_RE.search(name):
        return 100.0
    m = GRAM_RE.search(name)
    if m:
        return float(m.group(1))
    return None


def _single_serving_ml(name: str) -> float | None:
    """从名称里解析单份毫升数：`200ml/每盒`、`250ml`。"""
    if PER100ML_RE.search(name):
        return 100.0
    m = ML_RE.search(name)
    if m:
        return float(m.group(1))
    return None


def unit_factor(name: str, qty: float, unit: str | None) -> float:
    """把用户给的数量换算成「份数」。"""
    per100 = bool(PER100_RE.search(name))
    per100ml = bool(PER100ML_RE.search(name))
    serving = _single_serving_grams(name)
    serving_ml = _single_serving_ml(name)

    if per100:
        if unit in ("个", "袋", "盒", "份"):
            return qty
        return qty / 100.0

    if per100ml:
        if unit in ("个", "袋", "盒", "份"):
            return qty
        return qty / 100.0

    if unit == "g":
        if serving:
            return qty / serving
        raise ValueError(f"{name} 没有单份克数，无法按克换算")

    if unit == "ml":
        if serving_ml:
            return qty / serving_ml
        raise ValueError(f"{name} 没有单份毫升数，无法按 ml 换算")

    if unit in ("个", "袋", "盒", "份"):
        return qty

    # 无单位：小数字当份数，大数字当克数/毫升数
    if serving and qty > 10:
        return qty / serving
    if serving_ml and qty > 10:
        return qty / serving_ml
    return qty


def find_food(food_db: Iterable[dict], item: Item) -> dict:
    rows = list(food_db)
    by_code = {int(r["code"]): r for r in rows if r.get("code") is not None}

    if item.code is not None:
        row = by_code.get(item.code)
        if row is None:
            raise FoodNotFound(f"编号 {item.code} 不在食品库")
        if item.name:
            a, b = _norm(str(row["name"])), _norm(item.name)
            if a != b and a not in b and b not in a:
                raise FoodAmbiguous(
                    f"编号 {item.code} 现在叫「{row['name']}」，你说的是「{item.name}」，按哪个算？"
                )
        return row

    if item.name:
        target = _norm(item.name)
        exact = [r for r in rows if _norm(str(r["name"])) == target]
        if len(exact) == 1:
            return exact[0]
        partial = [r for r in rows if target in _norm(str(r["name"])) or _norm(str(r["name"])) in target]
        if len(partial) == 1:
            return partial[0]
        if len(partial) > 1:
            raise FoodAmbiguous(f"「{item.name}」匹配到多条：{[r['name'] for r in partial]}")
    raise FoodNotFound(f"找不到食物：code={item.code} name={item.name}")


def calc_items(items: Iterable[Item], food_db: Iterable[dict]) -> dict[str, Any]:
    total = {"kcal": 0.0, "protein": 0.0, "fat": 0.0, "carbs": 0.0, "sodium": 0.0}
    detail = []
    for item in items:
        row = find_food(food_db, item)
        factor = unit_factor(str(row["name"]), item.qty, item.unit)
        line = {"code": row.get("code"), "name": row["name"], "servings": round(factor, 3)}
        for k in total:
            v = float(row.get(k) or 0) * factor
            line[k] = round(v, 2)
            total[k] += v
        detail.append(line)
    return {k: round(v, 2) for k, v in total.items()} | {"detail": detail}


def bmr(sex: str, weight_kg: float, height_cm: float, age: int) -> float:
    base = 10 * weight_kg + 6.25 * height_cm - 5 * age
    return round(base + (5 if sex.lower() in ("m", "male", "男") else -161), 1)


def exercise_kcal(
    weight_kg: float,
    run_km: float = 0.0,
    strength_min: float = 0.0,
    steps: int | None = None,
    other_met: float | None = None,
    other_hours: float = 0.0,
) -> float:
    kcal = run_km * weight_kg * 1.0
    kcal += (strength_min / 60.0) * 3.5 * weight_kg
    if run_km <= 0 and steps and steps > 3000:
        kcal += 30.0 * (steps - 3000) / 1000.0
    if other_met and other_hours:
        kcal += other_met * weight_kg * other_hours * 0.9
    return round(kcal, 1)


def judge(intake: dict, targets: dict) -> tuple[str, str, list[dict]]:
    keys = [("kcal", "热量"), ("protein", "蛋白"), ("fat", "脂肪"), ("carbs", "碳水")]
    hits, checks = 0, []
    for k, label in keys:
        t = float(targets[k])
        dev = (float(intake[k]) - t) / t
        ok = abs(dev) <= 0.10
        if dev < -0.10:
            kind = "low"
        elif dev > 0.10:
            kind = "high"
        else:
            kind = "ok"
        hits += ok
        checks.append({
            "key": k, "label": label,
            "value": round(float(intake[k]), 1), "target": round(t, 1),
            "dev": round(dev, 4), "ok": bool(ok), "kind": kind,
        })

    sodium_ok = float(intake["sodium"]) <= float(targets["sodium"])
    hits += sodium_ok
    checks.append({
        "key": "sodium", "label": "钠",
        "value": round(float(intake["sodium"]), 1), "target": float(targets["sodium"]),
        "dev": None, "ok": bool(sodium_ok), "kind": "ok" if sodium_ok else "high",
    })

    status = "达标" if hits >= 4 else ("部分达标" if hits == 3 else "未达标")
    kcal_check = checks[0]
    if kcal_check["kind"] == "low":
        status = f"{status}（热量偏少）"
    return status, f"{hits}/5", checks


def build_record(
    date: str,
    weight: float | None,
    meals: dict[str, dict],
    exercise: dict,
    targets: dict,
    profile: dict,
) -> dict:
    intake = {k: round(sum(float(m.get(k, 0)) for m in meals.values()), 1)
              for k in ("kcal", "protein", "fat", "carbs", "sodium")}

    status, score, checks = judge(intake, targets)

    burn = None
    if weight:
        base = bmr(profile.get("sex", "male"), weight,
                   float(profile["height_cm"]), int(profile["age"]))
        resting = round(base * 1.2)
        j = exercise_kcal(
            weight,
            run_km=float(exercise.get("run_km", 0) or 0),
            strength_min=float(exercise.get("strength_min", 0) or 0),
            steps=exercise.get("steps"),
            other_met=exercise.get("other_met"),
            other_hours=float(exercise.get("other_hours", 0) or 0),
        )
        total = round(resting + j)
        burn = {"bmr": base, "resting": resting, "exercise": round(j),
                "total": total, "deficit": round(total - intake["kcal"], 1)}
    else:
        status = "数据不全"

    note = build_note(intake, targets, burn, exercise, status, score, checks)
    return {
        "date": date,
        "weight": weight,
        "intake": intake,
        "burn": burn,
        "exercise": {
            "run_km": float(exercise.get("run_km", 0) or 0),
            "strength": exercise.get("strength", "无") or "无",
            "strength_min": exercise.get("strength_min"),
            "steps": exercise.get("steps"),
        },
        "status": status,
        "score": score,
        "checks": checks,
        "note": note,
        "meals": meals,
    }


def build_note(intake, targets, burn, exercise, status, score, checks=None) -> str:
    """P 列评价文本。模板见 rules/format.md §2，改这里必须同步 format_spec.NOTE_TAIL_RE。"""
    import format_spec as _fmt

    seg = []
    for k, label in (("kcal", "热量"), ("protein", "蛋白"),
                     ("fat", "脂肪"), ("carbs", "碳水")):
        v, t = float(intake[k]), float(targets[k])
        seg.append(f"{label}{v:.1f}({(v - t) / t * 100:+.1f}%)")

    na, tna = float(intake["sodium"]), float(targets["sodium"])
    diff = _fmt.round_half_away(abs(tna - na))
    seg.append(f"钠{na:.0f}({'剩' if na <= tna else '超'}{diff})")

    # P 列只放基础判定（rules/format.md §2）；「（热量偏少）」是 O 列的尾巴，
    # 带进 P 会让 NOTE_TAIL_RE 判不合规（2026-11-24 首次触发）
    label = status.replace("（热量偏少）", "")
    try:
        hits = int(str(score).split("/")[0])
    except ValueError:
        hits = 0
    if checks and hits == 4 and "（" not in status:
        failed = [c["label"] for c in checks if not c["ok"]]
        if failed:
            label = _fmt.judge_label(hits, failed)

    head = f"{score} {label}：" + "、".join(seg) + "。"

    if not burn:
        return head + "体重未报，消耗未算。"

    train = []
    if exercise.get("run_km"):
        train.append(f"跑{float(exercise['run_km']):g}km")
    if exercise.get("strength_min"):
        train.append(f"力量{float(exercise['strength_min']):g}min")
    if exercise.get("other_hours"):
        train.append(f"其他{float(exercise['other_hours']):g}h")
    tail_train = "，".join(train) if train else "无跑无练"

    g = float(burn["deficit"])
    gap = f"+{_fmt.round_half_away(g)}" if g >= 0 else f"-{_fmt.round_half_away(-g)}"
    total = _fmt.round_half_away(float(burn["total"]))
    steps = int(exercise.get("steps") or 0)

    return head + f"{tail_train}，{steps}步；K={total}，缺口{gap}。"


def render_six_rows(record: dict, targets: dict) -> str:
    meals = record.get("meals") or {}
    order = [("breakfast", "早"), ("lunch", "午"), ("dinner", "晚"), ("post_workout", "练后")]
    lines = ["| | 热量 | 蛋白 | 脂肪 | 碳水 | 钠 |", "|---|---|---|---|---|---|"]
    for key, label in order:
        m = meals.get(key) or {}
        lines.append(f"| {label} | {m.get('kcal', 0):.0f} | {m.get('protein', 0):.1f} | "
                     f"{m.get('fat', 0):.1f} | {m.get('carbs', 0):.1f} | {m.get('sodium', 0):.0f} |")
    i = record["intake"]
    lines.append(f"| 合计 | {i['kcal']:.0f} | {i['protein']:.1f} | {i['fat']:.1f} | {i['carbs']:.1f} | {i['sodium']:.0f} |")
    lines.append(f"| 目标 | {targets['kcal']:.0f} | {targets['protein']:.0f} | {targets['fat']:.0f} | "
                 f"{targets['carbs']:.0f} | ≤{targets['sodium']:.0f} |")
    lines.append(f"| 差 | {i['kcal']-targets['kcal']:+.0f} | {i['protein']-targets['protein']:+.1f} | "
                 f"{i['fat']-targets['fat']:+.1f} | {i['carbs']-targets['carbs']:+.1f} | "
                 f"{'剩' if i['sodium']<=targets['sodium'] else '超'} {abs(i['sodium']-targets['sodium']):.0f} |")
    text = "\n".join(lines)

    if record.get("burn"):
        d = record["burn"]["deficit"]
        lo, hi = targets.get("deficit_min"), targets.get("deficit_max")
        if lo is not None:
            if d < lo:
                tag = "偏低"
            elif hi is not None and d > hi:
                tag = "偏高"
            else:
                tag = "合理"
            rng = f"{lo:.0f}" if hi is None or hi == lo else f"{lo:.0f}–{hi:.0f}"
            text += f"\n\n缺口 {d:.0f}（目标 {rng}，{tag}）"
        else:
            text += f"\n\n缺口 {d:.0f}"
    return text


def to_payload(record: dict, workbook: str, sheet: str = "每日总结") -> dict:
    cells = {
        "A": record["date"],
        "B": record["weight"],
        "C": record["intake"]["kcal"],
        "D": record["intake"]["protein"],
        "E": record["intake"]["fat"],
        "F": record["intake"]["carbs"],
        "G": record["intake"]["sodium"],
        "L": record["exercise"]["run_km"],
        "M": record["exercise"]["strength"],
        "N": record["exercise"]["steps"],
        "O": record["status"],
        "P": record["note"],
    }
    if record.get("burn"):
        cells["H"] = record["burn"]["resting"]
        cells["I"] = record["burn"]["exercise"]
    cells = {k: v for k, v in cells.items() if v is not None}
    payload = {
        "workbook": workbook,
        "sheet": sheet,
        "mode": "append",
        "status": record["status"],
        "cells": cells,
        "formulas": {
            "J": '=IF(OR($A{row}="",$H{row}=""),"",H{row}+I{row})',
            "K": '=IF(OR($A{row}="",$J{row}=""),"",J{row}-C{row})',
        },
        "format": {
            "rowHeight": 120,
            "wrap": ["P"],
            "bold": ["A", "O"],
            "numberFormat": {"A": "@", "B": "0.00"},
        },
    }
    if record.get("checks") is not None:
        payload["checks"] = record["checks"]
    return payload


if __name__ == "__main__":
    import argparse

    ap = argparse.ArgumentParser(description="纯计算示例")
    ap.add_argument("--food-db", required=True, help="食品库 JSON")
    ap.add_argument("--codes", required=True, help="编号串，如 1*35g+2+3")
    args = ap.parse_args()
    db = json.load(open(args.food_db, encoding="utf-8"))
    print(json.dumps(calc_items(parse_code_string(args.codes), db), ensure_ascii=False, indent=2))
