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


class FoodIncomplete(Exception):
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
        if row.get("incomplete") or all(row.get(k) is None for k in total):
            raise FoodIncomplete(
                f"编号 {row.get('code')}「{row['name']}」营养值为空，不能当 0 算，请先补全营养表或改按菜品估算"
            )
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
    if steps:
        non_run_steps = max(0, int(steps) - round(run_km * 1100))
        if non_run_steps > 3000:
            kcal += 30.0 * (non_run_steps - 3000) / 1000.0
    if other_met and other_hours:
        kcal += other_met * weight_kg * other_hours * 0.9
    return round(kcal, 1)


def resolve_daily_targets(base_targets: dict, burn: dict | None, exercise: dict | None) -> dict:
    """按当日消耗 K 与出汗量计算动态目标；无体重或显式关闭 dynamic 时保持基准。"""
    if not burn or base_targets.get("dynamic") is False:
        return dict(base_targets)

    dmin = base_targets.get("deficit_min")
    dmax = base_targets.get("deficit_max")
    if dmin is not None and dmax is not None:
        target_def = (float(dmin) + float(dmax)) / 2.0
    elif dmin is not None:
        target_def = float(dmin)
    else:
        target_def = 400.0

    base_kcal = float(base_targets["kcal"])
    floor_kcal = max(1500.0, base_kcal - 100.0)
    ceil_kcal = base_kcal + 750.0
    dyn_kcal = round(min(max(float(burn["total"]) - target_def, floor_kcal), ceil_kcal))

    base_p = float(base_targets["protein"])
    base_f = float(base_targets["fat"])
    dyn_carbs = round(max(0.0, (dyn_kcal - base_p * 4.0 - base_f * 9.0) / 4.0))

    ex = exercise or {}
    run_km = float(ex.get("run_km") or 0)
    other_h = float(ex.get("other_hours") or 0)
    extra_na = min(1200, round((run_km / 5.0 + other_h) * 400))
    dyn_na = round(float(base_targets["sodium"]) + extra_na)

    return {
        **base_targets,
        "kcal": dyn_kcal,
        "protein": base_p,
        "fat": base_f,
        "carbs": dyn_carbs,
        "sodium": dyn_na,
    }


def judge(intake: dict, targets: dict) -> tuple[str, str, list[dict]]:
    hits, checks = 0, []
    for k, label in (("kcal", "热量"), ("protein", "蛋白"), ("fat", "脂肪"), ("carbs", "碳水")):
        t = float(targets[k])
        val = float(intake[k])
        dev = (val - t) / t
        if k == "protein":
            if dev < -0.10:
                ok, kind = False, "low"
            elif val > max(t * 1.35, 170.0):
                ok, kind = True, "high"
            else:
                ok, kind = True, "ok"
        else:
            ok = abs(dev) <= 0.10
            kind = "low" if dev < -0.10 else ("high" if dev > 0.10 else "ok")
        hits += ok
        checks.append({
            "key": k, "label": label,
            "value": round(val, 1), "target": round(t, 1),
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


def _is_training_day(d: dict) -> bool:
    return bool(
        float(d.get("run_km") or 0) > 0
        or str(d.get("strength") or "").strip() == "有"
        or float(d.get("other_hours") or 0) > 0
        or float(d.get("exercise_kcal") or 0) >= 150
    )


def check_fatigue(history: list[dict] | None, record: dict) -> list[str]:
    """过劳熔断与低热量红黄灯检查。"""
    warnings: list[str] = []
    ex = record.get("exercise") or {}
    burn = record.get("burn")
    today = {
        "date": record.get("date"),
        "run_km": float(ex.get("run_km") or 0),
        "strength": ex.get("strength") or "无",
        "exercise_kcal": float(burn["exercise"]) if burn else 0.0,
    }
    days = list(history or []) + [today]

    streak = 0
    for d in reversed(days):
        if _is_training_day(d):
            streak += 1
        else:
            break
    if streak >= 5:
        warnings.append(
            f"🔴 过劳红灯：已连续训练 {streak} 天无完全休息日，明天必须安排完全休息日，严禁加跑量！"
        )

    if burn and burn.get("deficit") is not None and float(burn["deficit"]) > 750:
        warnings.append(
            f"🔴 缺口过大红灯：今日缺口 {int(round(burn['deficit']))} kcal（>750），"
            "极易引发后续暴食反扑，建议练后补碳水或明早适当加餐。"
        )

    kcal_check = next((c for c in record.get("checks", []) if c["key"] == "kcal"), None)
    if kcal_check and kcal_check["kind"] == "low":
        warnings.append(
            f"🟡 热量偏少提醒：低于今日动态目标（{kcal_check['target']:.0f} kcal），"
            "连续两天偏少会掉肌肉并拉高饥饿素。"
        )

    run7 = sum(float(d.get("run_km") or 0) for d in days[-7:])
    if run7 > 35.0:
        warnings.append(
            f"🟡 周跑量提醒：近 7 天累计跑 {run7:.1f}km（建议 20–25km），"
            "注意下肢恢复，减脂期别拿跑量硬补缺口。"
        )
    return warnings


def _meals_empty(meals: dict[str, dict] | None) -> bool:
    if not meals:
        return True
    keys = ("kcal", "protein", "fat", "carbs", "sodium")
    return all(float((m or {}).get(k, 0) or 0) == 0 for m in meals.values() for k in keys)


def build_record(
    date: str,
    weight: float | None,
    meals: dict[str, dict] | None,
    exercise: dict,
    targets: dict,
    profile: dict,
    ref_weight: float | None = None,
    history: list[dict] | None = None,
) -> dict:
    intake_missing = _meals_empty(meals)
    intake = None if intake_missing else {
        k: round(sum(float(m.get(k, 0)) for m in meals.values()), 1)
        for k in ("kcal", "protein", "fat", "carbs", "sodium")
    }

    burn = None
    if weight:
        bmr_w = float(ref_weight) if ref_weight is not None else float(weight)
        base = bmr(profile.get("sex", "male"), bmr_w,
                   float(profile["height_cm"]), int(profile["age"]))
        resting = round(base * 1.2)
        j = exercise_kcal(
            float(weight),
            run_km=float(exercise.get("run_km", 0) or 0),
            strength_min=float(exercise.get("strength_min", 0) or 0),
            steps=exercise.get("steps"),
            other_met=exercise.get("other_met"),
            other_hours=float(exercise.get("other_hours", 0) or 0),
        )
        total = round(resting + j)
        deficit = None if intake is None else round(total - intake["kcal"], 1)
        burn = {"bmr": base, "resting": resting, "exercise": round(j),
                "total": total, "deficit": deficit}

    effective_targets = resolve_daily_targets(targets, burn, exercise)
    if intake is None:
        status, score, checks = "数据不全", None, []
    else:
        status, score, checks = judge(intake, effective_targets)
        if not weight:
            status = "数据不全"

    note = build_note(
        intake, effective_targets, burn, exercise, status, score, checks,
        base_targets=targets,
    )
    record = {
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
        "effective_targets": {
            k: effective_targets[k]
            for k in ("kcal", "protein", "fat", "carbs", "sodium", "deficit_min", "deficit_max")
            if k in effective_targets
        },
        "note": note,
        "meals": meals or {},
    }
    record["warnings"] = check_fatigue(history, record)
    return record


def build_note(
    intake,
    targets,
    burn,
    exercise,
    status,
    score,
    checks=None,
    base_targets: dict | None = None,
) -> str:
    """P 列评价文本。模板见 rules/format.md §2，改这里必须同步 format_spec.NOTE_TAIL_RE。"""
    import format_spec as _fmt

    train = []
    if exercise.get("run_km"):
        train.append(f"跑{float(exercise['run_km']):g}km")
    if exercise.get("strength_min"):
        train.append(f"力量{float(exercise['strength_min']):g}min")
    if exercise.get("other_hours"):
        # 允许指定项目名（羽毛球/游泳…），默认「其他」；见 rules/format.md §2
        train.append(f"{exercise.get('other_label') or '其他'}"
                     f"{float(exercise['other_hours']):g}h")
    tail_train = "，".join(train) if train else "无跑无练"
    steps = int(exercise.get("steps") or 0)

    if intake is None:
        head = "饮食未记（仅记体重与运动）："
        if not burn:
            return head + "体重未报，消耗未算。"
        total = _fmt.round_half_away(float(burn["total"]))
        return head + f"{tail_train}，{steps}步；K={total}。仅跟踪体重与运动趋势。"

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

    g = float(burn["deficit"])
    gap = f"+{_fmt.round_half_away(g)}" if g >= 0 else f"-{_fmt.round_half_away(-g)}"
    total = _fmt.round_half_away(float(burn["total"]))

    tail = head + f"{tail_train}，{steps}步；K={total}，缺口{gap}。"
    if base_targets and (
        round(float(targets["kcal"])) != round(float(base_targets["kcal"]))
        or round(float(targets["sodium"])) != round(float(base_targets["sodium"]))
    ):
        tail += f"动态目标{float(targets['kcal']):.0f}kcal/碳水{float(targets['carbs']):.0f}g/钠≤{float(targets['sodium']):.0f}。"
    return tail


def render_six_rows(record: dict, targets: dict) -> str:
    if record.get("intake") is None:
        lines = ["【只记体重/运动模式（饮食未记，C–G 留空）】"]
        w_str = f"{record['weight']:.2f} kg" if record.get("weight") else "未报"
        if record.get("burn"):
            b = record["burn"]
            lines.append(
                f"体重：{w_str}｜静息：{b['resting']}｜运动：{b['exercise']}｜总消耗 K：{b['total']}"
            )
        else:
            lines.append(f"体重：{w_str}｜消耗未算")
        for w in record.get("warnings") or []:
            lines.append(w)
        return "\n".join(lines)

    eff = record.get("effective_targets") or targets
    meals = record.get("meals") or {}
    lines = ["| | 热量 | 蛋白 | 脂肪 | 碳水 | 钠 |", "|---|---|---|---|---|---|"]

    def _fmt_row(label: str, m: dict) -> str:
        return (
            f"| {label} | {m.get('kcal', 0):.0f} | {m.get('protein', 0):.1f} | "
            f"{m.get('fat', 0):.1f} | {m.get('carbs', 0):.1f} | {m.get('sodium', 0):.0f} |"
        )

    for key, label in (("breakfast", "早"), ("lunch", "午"), ("dinner", "晚")):
        lines.append(_fmt_row(label, meals.get(key) or {}))

    eaten = {
        k: sum(float((meals.get(m) or {}).get(k, 0)) for m in ("breakfast", "lunch", "dinner"))
        for k in ("kcal", "protein", "fat", "carbs", "sodium")
    }
    lines.append(_fmt_row("已吃合计", eaten))
    lines.append(_fmt_row("练后", meals.get("post_workout") or {}))

    i = record["intake"]
    lines.append(_fmt_row("合计", i))
    lines.append(
        f"| 目标 | {eff['kcal']:.0f} | {eff['protein']:.0f} | {eff['fat']:.0f} | "
        f"{eff['carbs']:.0f} | ≤{eff['sodium']:.0f} |"
    )
    lines.append(
        f"| 差 | {i['kcal']-eff['kcal']:+.0f} | {i['protein']-eff['protein']:+.1f} | "
        f"{i['fat']-eff['fat']:+.1f} | {i['carbs']-eff['carbs']:+.1f} | "
        f"{'剩' if i['sodium']<=eff['sodium'] else '超'} {abs(i['sodium']-eff['sodium']):.0f} |"
    )
    text = "\n".join(lines)

    if record.get("burn"):
        d = record["burn"]["deficit"]
        lo, hi = eff.get("deficit_min"), eff.get("deficit_max")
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

    if round(float(eff["kcal"])) != round(float(targets["kcal"])) or round(float(eff["sodium"])) != round(float(targets["sodium"])):
        text += (
            f"\n动态目标：热量 {eff['kcal']:.0f}（基准 {targets['kcal']:.0f}）"
            f" / 碳水 {eff['carbs']:.0f}g / 钠 ≤{eff['sodium']:.0f}mg"
        )

    for w in record.get("warnings") or []:
        text += f"\n{w}"
    return text


def to_payload(record: dict, workbook: str, sheet: str = "每日总结") -> dict:
    intake = record.get("intake") or {}
    cells = {
        "A": record["date"],
        "B": record["weight"],
        "C": intake.get("kcal"),
        "D": intake.get("protein"),
        "E": intake.get("fat"),
        "F": intake.get("carbs"),
        "G": intake.get("sodium"),
        "L": record["exercise"]["run_km"] or "无",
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
