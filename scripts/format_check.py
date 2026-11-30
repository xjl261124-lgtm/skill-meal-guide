#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按 rules/format.md 校验一个已写好的工作簿。

    python scripts/format_check.py --workbook "C:\\Users\\me\\Desktop\\My-meal-guide.xlsx"
    python scripts/format_check.py --workbook ... --rows 17-24

只读，不改进程、不改文件。退出码 1 表示有不符合格式的行。
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
import format_spec as fmt  # noqa: E402


def parse_rows(spec: str | None, last: int) -> list[int]:
    if not spec:
        return list(range(3, last + 1))
    out: list[int] = []
    for part in spec.split(","):
        part = part.strip()
        if "-" in part:
            a, b = part.split("-", 1)
            out.extend(range(int(a), int(b) + 1))
        elif part:
            out.append(int(part))
    return out


def check_row(ws, r: int) -> list[str]:
    bad: list[str] = []
    date = ws.cell(row=r, column=1).value
    if not date:
        return bad

    for col, (numfmt, bold) in fmt.COLUMN_STYLES.items():
        cell = ws[f"{col}{r}"]
        if str(cell.number_format) != numfmt:
            bad.append(f"{col}{r} 格式 {cell.number_format!r} ≠ {numfmt!r}")
        cell_bold = bool(cell.font and cell.font.bold)
        if cell_bold != bold:
            bad.append(f"{col}{r} 加粗 {cell_bold} ≠ {bold}")
        if cell.font and cell.font.name and cell.font.name != fmt.FONT_NAME:
            bad.append(f"{col}{r} 字体 {cell.font.name} ≠ {fmt.FONT_NAME}")
        want_align = fmt.horizontal_align(col)
        got_align = cell.alignment.horizontal
        got_val = {"center": fmt.ALIGN_CENTER, "left": fmt.ALIGN_LEFT}.get(str(got_align), got_align)
        if got_val != want_align:
            bad.append(f"{col}{r} 水平对齐 {got_align} ≠ {want_align}")

    height = ws.row_dimensions[r].height
    if height is None or abs(float(height) - fmt.ROW_HEIGHT) > 0.5:
        bad.append(f"R{r} 行高 {height} ≠ {fmt.ROW_HEIGHT}")

    status = str(ws[f"O{r}"].value or "")
    if not any(status.startswith(s) for s in fmt.STATUS_VALUES):
        bad.append(f"O{r} 判定 {status!r} 不在 {fmt.STATUS_VALUES}")

    # J/K 公式必须与 schema/workbook.md 一致；不一致时 Excel 只给个绿三角，没人会去看
    exp_j = f'=IF(OR($A{r}="",$H{r}=""),"",H{r}+I{r})'
    exp_k = f'=IF(OR($A{r}="",$J{r}=""),"",J{r}-C{r})'
    for col, exp in (("J", exp_j), ("K", exp_k)):
        got = str(ws[f"{col}{r}"].value or "")
        if got != exp:
            bad.append(f"{col}{r} 公式与 schema 不一致：{got}")

    # M 列只允许「有 / 无」——加了括号标注就是格式漂移（2026-11-26 发生过）
    m_val = str(ws[f"M{r}"].value or "").strip()
    if m_val not in ("", "有", "无"):
        bad.append(f"M{r} 力量列只写「有/无」：{m_val!r}")

    if r < fmt.TEMPLATE_FROM_ROW:
        return bad

    note = str(ws[f"P{r}"].value or "")
    if not fmt.note_match(note):
        bad.append(f"P{r} 不符合模板：{note[:40]}…")

    return bad


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--workbook", required=True)
    ap.add_argument("--rows", default=None, help="如 17-24,26；默认整张表")
    args = ap.parse_args()

    path = Path(args.workbook)
    if not path.exists():
        print(f"找不到工作簿：{path}")
        return 2

    wb = openpyxl.load_workbook(path, data_only=False)
    ws = wb["每日总结"]
    rows = parse_rows(args.rows, ws.max_row)

    problems: list[tuple[int, str]] = []
    for r in rows:
        for msg in check_row(ws, r):
            problems.append((r, msg))

    checked = sum(1 for r in rows if ws.cell(row=r, column=1).value)
    if not problems:
        print(f"OK  {checked} 行全部符合 rules/format.md")
        return 0

    for r, msg in problems:
        print(f"R{r}: {msg}")
    print(f"\n{len(problems)} 处不符合（检查了 {checked} 行）")
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
