#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""读工作簿 + 日报输入 → 生成标准记录、payload 和六行表（不写表）。

用法：
    python scripts/settle.py --workbook "膳食记录.xlsx" --input examples/day-sample.json --out out/
"""
from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

import openpyxl

import calc


def read_food_db(ws) -> list[dict]:
    hdr = [str(ws.cell(row=2, column=c).value or "") for c in range(1, 8)]
    if "编号" not in hdr[0] or "名称" not in hdr[1]:
        raise SystemExit(f"食品数据库表头不符：{hdr}")
    rows = []
    for r in range(3, ws.max_row + 1):
        code = ws.cell(row=r, column=1).value
        name = ws.cell(row=r, column=2).value
        if not name:
            continue
        rows.append({
            "code": int(code) if isinstance(code, (int, float)) else code,
            "name": str(name).strip(),
            "kcal": ws.cell(row=r, column=3).value or 0,
            "protein": ws.cell(row=r, column=4).value or 0,
            "fat": ws.cell(row=r, column=5).value or 0,
            "carbs": ws.cell(row=r, column=6).value or 0,
            "sodium": ws.cell(row=r, column=7).value or 0,
        })
    return rows


def read_targets(ws) -> dict:
    found = {}
    for r in range(1, ws.max_row + 1):
        k = str(ws.cell(row=r, column=1).value or "").strip()
        v = ws.cell(row=r, column=2).value
        if v is None:
            continue

        if "目标缺口" in k and "deficit_min" not in found:
            nums = re.findall(r"\d+(?:\.\d+)?", str(v))
            if len(nums) >= 2:
                found["deficit_min"] = float(nums[0])
                found["deficit_max"] = float(nums[1])
            elif len(nums) == 1:
                found["deficit_min"] = found["deficit_max"] = float(nums[0])

        for key, name in (("kcal", "热量"), ("protein", "蛋白"), ("fat", "脂肪"),
                          ("carbs", "碳水"), ("sodium", "钠")):
            if key in found:
                continue
            if name in k and not (name == "脂肪" and "饱和" in k):
                if isinstance(v, (int, float)):
                    found[key] = float(v)
                else:
                    m = re.search(r"[\d.]+", str(v))
                    if m:
                        found[key] = float(m.group())

    missing = [k for k in ("kcal", "protein", "fat", "carbs", "sodium") if k not in found]
    if missing:
        raise SystemExit(f"目标参数缺：{missing}")
    return found


def read_profile(ws, override: dict | None = None) -> dict:
    p = dict(override or {})
    for r in range(1, ws.max_row + 1):
        k = str(ws.cell(row=r, column=1).value or "").strip()
        v = ws.cell(row=r, column=2).value
        if v is None:
            continue

        if "性别" in k and "年龄" in k:
            if "age" not in p:
                m = re.search(r"(\d+)", str(v))
                if m:
                    p["age"] = int(m.group(1))
            if "sex" not in p:
                p["sex"] = "male" if "男" in str(v) else "female"
        elif k.startswith("年龄") and "age" not in p:
            m = re.search(r"(\d+)", str(v))
            if m:
                p["age"] = int(m.group(1))
        elif k.startswith("性别") and "sex" not in p:
            p["sex"] = "male" if "男" in str(v) else "female"
        elif k.startswith("身高") and "height_cm" not in p:
            m = re.search(r"[\d.]+", str(v))
            if m:
                p["height_cm"] = float(m.group())

    if "age" not in p or "height_cm" not in p:
        raise SystemExit("目标参数里找不到性别/年龄/身高，请用 --profile 传入")
    return p


def find_existing_row(ws, date: str) -> int | None:
    for r in range(3, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if v is not None and str(v).strip() == str(date).strip():
            return r
    return None


def meal_totals(meals: dict, db: list[dict]) -> dict[str, dict]:
    out = {}
    for key in ("breakfast", "lunch", "dinner", "post_workout"):
        raw = meals.get(key)
        if not raw:
            out[key] = {"kcal": 0, "protein": 0, "fat": 0, "carbs": 0, "sodium": 0}
            continue
        codes = raw["codes"] if isinstance(raw, dict) else str(raw)
        items = calc.parse_code_string(codes)
        res = calc.calc_items(items, db)
        out[key] = {k: res[k] for k in ("kcal", "protein", "fat", "carbs", "sodium")}
    return out


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--workbook", required=True)
    ap.add_argument("--input", required=True, help="日报 JSON")
    ap.add_argument("--out", default="out", help="输出目录")
    ap.add_argument("--profile", help="profile JSON（性别/年龄/身高）")
    args = ap.parse_args()

    wb = openpyxl.load_workbook(args.workbook, data_only=True)
    db = read_food_db(wb["食品数据库"])
    targets = read_targets(wb["目标参数"])
    prof_override = json.loads(Path(args.profile).read_text(encoding="utf-8")) if args.profile else None
    profile = read_profile(wb["目标参数"], prof_override)

    day = json.loads(Path(args.input).read_text(encoding="utf-8"))
    meals = meal_totals(day.get("meals") or {}, db)
    exercise = day.get("exercise") or {}

    record = calc.build_record(
        date=day["date"],
        weight=day.get("weight"),
        meals=meals,
        exercise=exercise,
        targets=targets,
        profile=profile,
    )
    payload = calc.to_payload(record, str(Path(args.workbook).resolve()))
    existing = find_existing_row(wb["每日总结"], day["date"])
    if existing:
        payload["mode"] = "update"
        payload["row"] = existing

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    (out / "row.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    (out / "record.json").write_text(json.dumps(record, ensure_ascii=False, indent=2), encoding="utf-8")
    md = calc.render_six_rows(record, targets)
    (out / "day.md").write_text(md + "\n\n" + record["note"] + "\n", encoding="utf-8")

    print(md)
    print()
    print(record["note"])
    print(f"\n已生成：{out/'row.json'}  {out/'record.json'}  {out/'day.md'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
