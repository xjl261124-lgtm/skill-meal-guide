#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""自检：在临时目录建表、结算、写入，跑一遍验收清单。

    python scripts/selftest.py
"""
from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
PY = sys.executable
sys.path.insert(0, str(ROOT / "scripts"))
import calc  # noqa: E402
import format_spec  # noqa: E402

checks: list[tuple[bool, str]] = []


def check(ok: bool, msg: str):
    checks.append((bool(ok), msg))
    print(("PASS  " if ok else "FAIL  ") + msg)


def run(args, cwd=ROOT, allow_fail=False):
    r = subprocess.run(args, cwd=cwd, capture_output=True, text=True, encoding="utf-8")
    if r.returncode != 0 and not allow_fail:
        print(r.stdout)
        print(r.stderr)
        raise SystemExit(f"命令失败：{' '.join(map(str, args))}")
    return r.stdout


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="meal-guide-selftest-"))
    book = tmp / "sample.xlsx"

    run([PY, "scripts/build_workbook.py", "--out", str(book),
         "--profile", "examples/profile-sample.json",
         "--food-db", "examples/food-db-sample.json"])

    wb = openpyxl.load_workbook(book)
    check(wb.sheetnames == ["每日总结", "食品数据库", "膳食指南", "目标参数"], "四表齐全")

    ws = wb["每日总结"]
    check("日期" in str(ws["A2"].value) and "评价" in str(ws["P2"].value), "每日总结表头")
    check(str(ws["J3"].value).startswith("=IF(") and str(ws["K3"].value).startswith("=IF("), "J/K 是公式")
    check("OR(" in str(ws["J3"].value) and "OR(" in str(ws["K3"].value), "J/K 带 OR 空值保护")

    db = wb["食品数据库"]
    check(db["A2"].value == "编号" and db["G2"].value == "钠(mg)", "食品数据库表头")
    check(db["B3"].value is not None, "示例食品已写入")

    guide = wb["膳食指南"]
    sections = [v for v in (guide.cell(row=r, column=1).value for r in range(1, guide.max_row + 1))
                if v and str(v)[0] in "一二三四五六七八九十" and "、" in str(v)]
    check(len(sections) == 11, f"指南 11 节（实际 {len(sections)}）")

    targets = wb["目标参数"]
    blocks = [v for v in (targets.cell(row=r, column=1).value for r in range(1, targets.max_row + 1))
              if v and "★" in str(v)]
    check(len(blocks) == 6, f"目标参数 6 块（实际 {len(blocks)}）")

    out = tmp / "out"
    run([PY, "scripts/settle.py", "--workbook", str(book),
         "--input", "examples/day-sample.json", "--out", str(out)])
    row = json.loads((out / "row.json").read_text(encoding="utf-8"))
    check(abs(row["cells"]["C"] - 2124.0) < 1, f"热量结算 = {row['cells']['C']}")
    check(row["cells"]["O"] == "达标", f"判定 = {row['cells']['O']}")
    check("J" in row.get("formulas", {}), "payload 带 J/K 公式")
    check(len(row.get("checks", [])) == 5, "payload 带五项判定明细")

    # ml 不能被当成份数
    food = json.loads((ROOT / "examples/food-db-sample.json").read_text(encoding="utf-8"))
    ml = calc.calc_items(calc.parse_code_string("2*200ml"), food)
    check(abs(ml["kcal"] - 132) < 1, f"2*200ml 按 1 盒折算（实际 {ml['kcal']}）")
    m200 = calc.calc_items(calc.parse_code_string("2*200"), food)
    check(abs(m200["kcal"] - 132) < 1, f"2*200 无单位也按 1 盒（实际 {m200['kcal']}）")

    # 热量偏少：O 列带尾巴
    targets = {"kcal": 2050, "protein": 140, "fat": 70, "carbs": 225, "sodium": 2300}
    profile = {"sex": "male", "height_cm": 175, "age": 24}
    meals = {"breakfast": {"kcal": 1800, "protein": 140, "fat": 70, "carbs": 225, "sodium": 2000},
             "lunch": {}, "dinner": {}, "post_workout": {}}
    low = calc.build_record("2026.11.23", 77.4, meals, {}, targets, profile)
    check(low["status"] == "达标（热量偏少）", f"热量偏低时 O = {low['status']}")
    check(next(c for c in low["checks"] if c["key"] == "kcal")["kind"] == "low", "热量 check.kind=low")

    # P 列模板（rules/format.md §2）
    note = calc.build_note(
        {"kcal": 2204.9, "protein": 112.8, "fat": 56.8, "carbs": 308.8, "sodium": 1473},
        {"kcal": 2050, "protein": 130, "fat": 58, "carbs": 250, "sodium": 2300},
        {"total": 2049, "deficit": -155.9},
        {"steps": 5129}, "部分达标", "3/5",
    )
    check(format_spec.note_match(note), f"P 列模板：{note[:24]}…")
    check("缺口-156" in note and "钠1473(剩827)" in note, "P 列缺口带符号、钠带剩/超")

    note4 = calc.build_note(
        {"kcal": 2178.0, "protein": 127.1, "fat": 53.9, "carbs": 300.5, "sodium": 1288},
        {"kcal": 2050, "protein": 130, "fat": 58, "carbs": 250, "sodium": 2300},
        {"total": 2204, "deficit": 26.1},
        {"steps": 7146}, "达标", "4/5",
        [{"key": "kcal", "label": "热量", "ok": True}, {"key": "protein", "label": "蛋白", "ok": True},
         {"key": "fat", "label": "脂肪", "ok": True}, {"key": "carbs", "label": "碳水", "ok": False},
         {"key": "sodium", "label": "钠", "ok": True}],
    )
    check(note4.startswith("4/5 达标(仅碳水未达)："), f"4/5 点名未达项：{note4[:16]}…")
    check(format_spec.note_match(note4), "4/5 文案符合模板")

    # 热量偏少的日子：O 带尾巴，P 不带，且仍要过模板
    note_low = calc.build_note(
        {"kcal": 1751.7, "protein": 114.7, "fat": 44.1, "carbs": 221.5, "sodium": 1265.5},
        {"kcal": 2050, "protein": 130, "fat": 58, "carbs": 250, "sodium": 2300},
        {"total": 2520, "deficit": 768.3},
        {"run_km": 5.31, "strength_min": 45, "steps": 10673},
        "未达标（热量偏少）", "1/5",
    )
    check(note_low.startswith("1/5 未达标："), f"偏少时 P 不带尾巴：{note_low[:14]}…")
    check(format_spec.note_match(note_low), "偏少文案仍符合 P 列模板")

    # 缺体重
    day = json.loads((ROOT / "examples/day-sample.json").read_text(encoding="utf-8"))
    day["weight"] = None
    (tmp / "day-noweight.json").write_text(json.dumps(day, ensure_ascii=False), encoding="utf-8")
    out2 = tmp / "out2"
    run([PY, "scripts/settle.py", "--workbook", str(book),
         "--input", str(tmp / "day-noweight.json"), "--out", str(out2)])
    row2 = json.loads((out2 / "row.json").read_text(encoding="utf-8"))
    check("H" not in row2["cells"] and row2["cells"]["O"] == "数据不全", "缺体重时 H/I 留空")
    check("formulas" in row2 and "OR(" in row2["formulas"]["J"], "缺体重时仍写 J/K，靠 OR 返回空")

    # 写入副本
    copy = tmp / "write-test.xlsx"
    shutil.copy(book, copy)
    payload = json.loads((out / "row.json").read_text(encoding="utf-8"))
    payload["workbook"] = str(copy)
    pfile = tmp / "payload.json"
    pfile.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")

    r1 = json.loads(run([PY, "adapters/xlsx_openpyxl.py", "--payload", str(pfile)]))
    check(r1.get("ok") and r1.get("row") == 3, f"首次写入 R{r1.get('row')}")
    r2 = json.loads(run([PY, "adapters/xlsx_openpyxl.py", "--payload", str(pfile)]))
    check(r2.get("ok") and r2.get("mode") == "update", "同日重复写入走 update")

    # 锁文件
    lock = copy.with_name("~$" + copy.name)
    lock.write_bytes(b"")
    r3 = json.loads(run([PY, "adapters/xlsx_openpyxl.py", "--payload", str(pfile)], allow_fail=True))
    check(r3.get("ok") is False and r3.get("reason") == "locked", "锁文件返回 locked")
    lock.unlink()

    failed = [c for c in checks if not c[0]]
    print(f"\n{len(checks) - len(failed)}/{len(checks)} 通过；临时目录：{tmp}")
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
