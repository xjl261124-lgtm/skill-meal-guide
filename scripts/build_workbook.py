#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""建四表工作簿。

用法：
    python scripts/build_workbook.py --out "膳食记录.xlsx" --profile examples/profile-sample.json
    python scripts/build_workbook.py --out "空白.xlsx" --empty
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import math
import re
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT = "微软雅黑"
BLUE = "FF3370FF"
DARK = "FF133C9A"
LIGHT = "FFDCE9FF"
THIN = Side(style="thin", color="FFBFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_title(ws, ncols: int, text: str):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(row=1, column=1, value=text)
    c.font = Font(name=FONT, size=15, bold=True, color="FFFFFFFF")
    c.fill = PatternFill("solid", fgColor=BLUE)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 37.35
    for i in range(1, ncols + 1):
        ws.cell(row=1, column=i).border = BORDER


def style_header(ws, headers: list[str], height=45.4):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=2, column=i, value=h)
        c.font = Font(name=FONT, size=11, bold=True, color="FFFFFFFF")
        c.fill = PatternFill("solid", fgColor=BLUE)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[2].height = height


def style_section(ws, row: int, ncols: int, text: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name=FONT, size=11, bold=True, color="FFFFFFFF")
    c.fill = PatternFill("solid", fgColor=DARK)
    c.alignment = Alignment(horizontal="left", vertical="center")
    for i in range(1, ncols + 1):
        ws.cell(row=row, column=i).border = BORDER


def style_cell(ws, row: int, col: int, value, fill=None, bold=False, align="center", fmt=None):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(name=FONT, size=11, bold=bold)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    c.border = BORDER
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if fmt:
        c.number_format = fmt


def set_widths(ws, widths: dict[str, float]):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def calc_targets(p: dict) -> dict:
    sex = p.get("sex", "male")
    w = float(p["weight_kg"])
    h = float(p["height_cm"])
    age = int(p["age"])
    tw = float(p["target_weight_kg"])
    today = dt.date.today()
    target_date = dt.date.fromisoformat(p.get("target_date") or (today + dt.timedelta(days=112)).isoformat())
    days = max((target_date - today).days, 28)

    bmr_v = 10 * w + 6.25 * h - 5 * age + (5 if sex in ("male", "m", "男") else -161)
    weekly_run = float(p.get("run_km_per_week") or 0)
    weekly_strength = float(p.get("strength_per_week") or 0) * 45
    daily_ex = weekly_run * w * 1.0 / 7 + weekly_strength / 60 * 3.5 * w / 7
    tdee = bmr_v * 1.2 + daily_ex

    need = (w - tw) * 7700 / days
    kcal = tdee - need
    warnings = []

    floor = 1500 if sex in ("male", "m", "男") else 1200
    if kcal < floor:
        warnings.append(f"按目标日期算出的热量 {kcal:.0f} 低于安全下限 {floor}，已上调；建议拉长周期。")
        kcal = floor
    cap = tdee * 0.25
    if need > cap:
        warnings.append(f"所需缺口 {need:.0f} 超过 TDEE 的 25%，已按上限 {cap:.0f} 计；周降会低于预期。")
        need = cap
        kcal = tdee - need

    protein = 1.8 * w
    fat = min(max(0.9 * w, kcal * 0.20 / 9), kcal * 0.30 / 9)
    carbs = max((kcal - protein * 4 - fat * 9) / 4, 0)

    weekly_loss = need * 7 / 7700
    if weekly_loss > 0.7:
        warnings.append(f"预计周降 {weekly_loss:.2f}kg 偏快，掉肌肉风险上升。")

    return {
        "sex": sex, "age": age, "height_cm": h, "weight_kg": w,
        "target_weight_kg": tw, "days": days, "target_date": target_date.isoformat(),
        "bmr": round(bmr_v, 1), "tdee": round(tdee), "deficit": round(need),
        "kcal": round(kcal), "protein": round(protein), "fat": round(fat),
        "carbs": round(carbs), "fiber": round(14 * kcal / 1000),
        "saturated_fat": round(kcal * 0.10 / 9), "sugar": 25,
        "weekly_loss": round(weekly_loss, 2), "warnings": warnings,
    }


def build_daily(ws, t: dict | None):
    headers = ["日期(主键)", "体重kg", "摄入热量", "蛋白g", "脂肪g", "碳水g", "钠mg",
               "静息消耗", "运动消耗", "总消耗", "热量缺口", "跑步km", "力量训练", "步数", "达标状态", "评价与建议"]
    if t:
        headers[2] = f"摄入热量{t['kcal']}"
        headers[3] = f"蛋白g   {t['protein']}"
        headers[4] = f"脂肪g   {t['fat']}"
        headers[5] = f"碳水g   {t['carbs']}"
        headers[6] = f"钠mg   {t['sodium'] if 'sodium' in t else 2300}"
    style_title(ws, 16, "每日总结")
    style_header(ws, headers)
    for r in range(3, 123):
        for c in range(1, 17):
            cell = ws.cell(row=r, column=c)
            cell.font = Font(name=FONT, size=11)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws[f"A{r}"].number_format = "@"
        ws[f"A{r}"].font = Font(name=FONT, size=11, bold=True)
        ws[f"B{r}"].number_format = "0.00"
        ws[f"J{r}"] = f'=IF(OR($A{r}="",$H{r}=""),"",H{r}+I{r})'
        ws[f"K{r}"] = f'=IF(OR($A{r}="",$J{r}=""),"",J{r}-C{r})'
        ws.row_dimensions[r].height = 78
    ws.freeze_panes = "A3"
    set_widths(ws, {"A": 15.4, "B": 9.5, "C": 11.8, "D": 10.7, "E": 10.7, "F": 10.7,
                    "G": 10.7, "H": 11.8, "I": 11.8, "J": 11.8, "K": 11.8,
                    "L": 9.5, "M": 16.5, "N": 10.7, "O": 11.8, "P": 44.9})


def build_food(ws, rows: list[dict] | None = None):
    style_title(ws, 7, "食品营养数据库")
    style_header(ws, ["编号", "食品名称", "热量(kcal)", "蛋白(g)", "脂肪(g)", "碳水(g)", "钠(mg)"], 15.75)
    for r in range(3, 36):
        for c in range(1, 8):
            cell = ws.cell(row=r, column=c)
            cell.font = Font(name=FONT, size=11)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 15.75
    for i, item in enumerate(rows or [], start=3):
        style_cell(ws, i, 1, item.get("code"), bold=True)
        style_cell(ws, i, 2, item.get("name"), align="left")
        for c, k in ((3, "kcal"), (4, "protein"), (5, "fat"), (6, "carbs"), (7, "sodium")):
            style_cell(ws, i, c, item.get(k, 0))
    ws.freeze_panes = "A3"
    set_widths(ws, {"A": 11.9, "B": 32.6, "C": 18.5, "D": 18.1, "E": 16.2, "F": 16.3, "G": 17.7})


def parse_guide(path: Path) -> list[tuple[str, list[list[str]]]]:
    sections: list[tuple[str, list[list[str]]]] = []
    cur = None
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith("## "):
            cur = (line[3:].strip(), [])
            sections.append(cur)
        elif line.startswith("|") and cur is not None:
            cells = [c.strip() for c in line.strip().strip("|").split("|")]
            if len(cells) != 3:
                continue
            if cells[0] in ("分类", "项目") or set(cells[0]) <= set("-: "):
                continue
            cur[1].append(cells)
    return sections


def build_guide(ws, guide_path: Path):
    style_title(ws, 3, "居民膳食指南 2025–2030 逐条详解（核心：Eat Real Food）")
    style_header(ws, ["分类", "条目", "详细内容 / 要求"], 15.75)
    row = 3
    for title, rows in parse_guide(guide_path):
        style_section(ws, row, 3, title)
        row += 1
        last_cat = None
        for cells in rows:
            cat, item, content = cells
            if cat and cat != last_cat:
                last_cat = cat
            style_cell(ws, row, 1, cat or last_cat, fill=LIGHT if row % 2 else None,
                       align="center", bold=bool(cat))
            style_cell(ws, row, 2, item, align="center")
            style_cell(ws, row, 3, content, align="left")
            ws.row_dimensions[row].height = 30 if len(content) < 60 else 45
            row += 1
    ws.freeze_panes = "A6"
    set_widths(ws, {"A": 14.2, "B": 18.9, "C": 101.7})


def build_targets(ws, t: dict | None, p: dict | None):
    style_title(ws, 4, "减脂目标参数")
    blocks = []
    if t:
        blocks = [
            ("★ 一、每日摄入目标", [
                ("项目", "目标", "单位", "说明"),
                ("热量", t["kcal"], "kcal", f"运动日 {t['kcal']}–{t['kcal']+100} / 休息日 {t['kcal']-100}–{t['kcal']-50}"),
                ("蛋白质", t["protein"], "g", f"1.8g/kg；指南 1.2–1.6g/kg"),
                ("脂肪", t["fat"], "g", f"约 0.9g/kg；饱和脂肪 ≤{t['saturated_fat']}g"),
                ("碳水", t["carbs"], "g", "剩余热量；全谷薯类优先"),
                ("膳食纤维", t["fiber"], "g", "14g/1000kcal；仅作参考"),
                ("钠", "≤2300", "mg", "上限；中式盐<5g≈2000 更严"),
                ("饱和脂肪", f"≤{t['saturated_fat']}", "g", "总热量 10%；参考项"),
                ("添加糖", f"≤{t['sugar']}", "g", "每餐 ≤10g；参考项"),
            ]),
            ("★ 二、能量与消耗模型（每日按体重重算）", [
                ("项目", "数值", "单位", "说明"),
                ("基础代谢 BMR", f"10×体重+6.25×{t['height_cm']}−5×{t['age']}+{'5' if t['sex'] in ('male','m','男') else '−161'}", "kcal", f"当前 {t['bmr']}"),
                ("日常消耗 I", "BMR×1.2", "kcal", f"当前约 {round(t['bmr']*1.2)}"),
                ("运动消耗 J", "跑步+力量+步数", "kcal", "跑步 1.0×体重×km；力量 3.5×体重×h；步数 30/千步（无跑步时）"),
                ("总消耗 K", "I+J", "kcal", "每日重算，不写死"),
                ("参考 TDEE", t["tdee"], "kcal", "BMR×1.2 + 日均运动"),
                ("目标缺口", f"{t['deficit']}–{t['deficit']+50}", "kcal", f"周降约 {t['weekly_loss']}kg"),
            ]),
            ("★ 三、身体与减脂基础", [
                ("项目", "数值", "单位", "说明"),
                ("性别/年龄", f"{'男' if t['sex'] in ('male','m','男') else '女'} / {t['age']}", "—", ""),
                ("身高", t["height_cm"], "cm", ""),
                ("当前体重", t["weight_kg"], "kg", ""),
                ("目标体重", t["target_weight_kg"], "kg", ""),
                ("周期", f"{dt.date.today().isoformat()}–{t['target_date']}", "—", f"{t['days']} 天"),
            ]),
            ("★ 四、进餐与运动节奏", [
                ("项目", "安排", "—", "说明"),
                ("进餐时间", "早 / 午 / 晚", "—", "按实际作息填"),
                ("跑步", f"每周 {p.get('run_km_per_week', 0)}km", "—", "按实际 km 记 L 列"),
                ("健身", f"每周 {p.get('strength_per_week', 0)} 次", "—", "记 M 列内容与时长"),
            ]),
            ("★ 五、执行与校验", [
                ("项目", "规则", "—", "说明"),
                ("达标判定", "五项≥4", "项", "热量/蛋白/脂肪/碳水/钠；3 项部分达标，≤2 未达标"),
                ("周校验", "7 日均值", "—", "连续两周跑偏才动目标"),
                ("称重", "晨起空腹", "—", "晨称记当天；晚称仅作基线"),
                ("缺项处理", "留空不估", "—", "体重缺→I/K/L 空，O 记「数据不全」"),
                ("数据来源", "食品数据库编号", "—", "每次计算前重读该表"),
            ]),
            ("★ 六、方案与口径", [
                ("项目", "规则", "—", "说明"),
                ("方案选择", "按目标日期", "—", f"缺口 {t['deficit']}，周降 {t['weekly_loss']}kg"),
                ("蔬菜记录", "不入表", "—", "按已吃够处理"),
                ("汇报格式", "每餐一行+合计+目标+差", "—", "五项：热量/蛋白/脂肪/碳水/钠"),
                ("周均口径", "每周日算 7 日均值", "—", "单日只记录不定罪"),
            ]),
        ]
    else:
        blocks = [
            ("★ 一、每日摄入目标", [("项目", "目标", "单位", "说明"), ("热量", "", "kcal", ""), ("蛋白质", "", "g", ""),
                                ("脂肪", "", "g", ""), ("碳水", "", "g", ""), ("膳食纤维", "", "g", ""), ("钠", "≤2300", "mg", "")]),
            ("★ 二、能量与消耗模型", [("项目", "数值", "单位", "说明"), ("基础代谢 BMR", "", "kcal", ""),
                                ("日常消耗 I", "BMR×1.2", "kcal", ""), ("运动消耗 J", "", "kcal", ""),
                                ("总消耗 K", "I+J", "kcal", ""), ("目标缺口", "", "kcal", "")]),
            ("★ 三、身体与减脂基础", [("项目", "数值", "单位", "说明"), ("性别/年龄", "", "—", ""), ("身高", "", "cm", ""),
                                ("当前体重", "", "kg", ""), ("目标体重", "", "kg", ""), ("周期", "", "—", "")]),
            ("★ 四、进餐与运动节奏", [("项目", "安排", "—", "说明"), ("进餐时间", "", "—", ""), ("跑步", "", "—", ""), ("健身", "", "—", "")]),
            ("★ 五、执行与校验", [("项目", "规则", "—", "说明"), ("达标判定", "五项≥4", "项", ""), ("周校验", "7 日均值", "—", ""),
                            ("称重", "晨起空腹", "—", ""), ("缺项处理", "留空不估", "—", ""), ("数据来源", "食品数据库编号", "—", "")]),
            ("★ 六、方案与口径", [("项目", "规则", "—", "说明"), ("方案选择", "", "—", ""), ("蔬菜记录", "不入表", "—", ""),
                            ("汇报格式", "每餐一行+合计+目标+差", "—", ""), ("周均口径", "每周日算 7 日均值", "—", "")]),
        ]

    row = 2
    for title, rows in blocks:
        style_section(ws, row, 4, title)
        row += 1
        for i, vals in enumerate(rows):
            is_head = i == 0
            for c, v in enumerate(vals, 1):
                style_cell(ws, row, c, v,
                           fill=BLUE if is_head else (LIGHT if i % 2 == 0 else None),
                           bold=is_head,
                           align="center" if c != 4 else "left")
                if is_head:
                    ws.cell(row=row, column=c).font = Font(name=FONT, size=11, bold=True, color="FFFFFFFF")
            ws.row_dimensions[row].height = 15
            row += 1
    set_widths(ws, {"A": 25.6, "B": 21.7, "C": 25.5, "D": 49.7})


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", required=True)
    ap.add_argument("--profile", help="profile JSON；省略则建空表")
    ap.add_argument("--empty", action="store_true", help="建空表（不读 profile）")
    ap.add_argument("--food-db", help="食品库 JSON（可选，写入示例数据）")
    ap.add_argument("--guide", default=str(Path(__file__).resolve().parent.parent / "docs" / "guide-2025-2030.md"))
    ap.add_argument("--force", action="store_true")
    args = ap.parse_args()

    out = Path(args.out)
    if out.exists() and not args.force:
        raise SystemExit(f"文件已存在：{out}。换一个名字，或加 --force（会覆盖）。")

    p, t = None, None
    if args.profile and not args.empty:
        p = json.loads(Path(args.profile).read_text(encoding="utf-8"))
        t = calc_targets(p)
        t["sodium"] = 2300

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "每日总结"
    ws2 = wb.create_sheet("食品数据库")
    ws3 = wb.create_sheet("膳食指南")
    ws4 = wb.create_sheet("目标参数")

    build_daily(ws1, t)
    food_rows = json.loads(Path(args.food_db).read_text(encoding="utf-8")) if args.food_db else None
    build_food(ws2, food_rows)
    build_guide(ws3, Path(args.guide))
    build_targets(ws4, t, p)

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)

    print(json.dumps({
        "ok": True,
        "out": str(out),
        "targets": t,
        "warnings": t.get("warnings", []) if t else [],
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
