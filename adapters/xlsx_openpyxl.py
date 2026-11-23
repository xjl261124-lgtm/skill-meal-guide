#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""openpyxl 写入适配器。

用法：
    python adapters/xlsx_openpyxl.py --payload row.json
    cat row.json | python adapters/xlsx_openpyxl.py

只做三件事：定位行、写单元格/公式/格式、回读校验。
不杀进程、不删锁文件、不重建工作簿。
"""
from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
import format_spec  # noqa: E402

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font
except ImportError:  # pragma: no cover
    print(json.dumps({
        "ok": False,
        "adapter": "openpyxl",
        "reason": "permission",
        "message": "未安装 openpyxl：pip install openpyxl",
        "fallback": "tsv",
    }, ensure_ascii=False))
    sys.exit(2)


def fail(reason: str, message: str) -> dict:
    return {"ok": False, "adapter": "openpyxl", "reason": reason,
            "message": message, "fallback": "tsv"}


def lock_path(workbook: str) -> Path:
    p = Path(workbook)
    return p.with_name("~$" + p.name)


def find_row(ws, mode: str, row, date_value: str) -> tuple[int, str]:
    if mode == "update":
        if row:
            return int(row), "update"
        for r in range(3, ws.max_row + 1):
            v = ws.cell(row=r, column=1).value
            if v is not None and str(v).strip() == str(date_value).strip():
                return r, "update"
        raise ValueError("update 模式找不到对应日期")

    # append：先看日期是否已存在
    for r in range(3, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if v is not None and str(v).strip() == str(date_value).strip():
            return r, "update"
    for r in range(3, ws.max_row + 2):
        if ws.cell(row=r, column=1).value in (None, ""):
            return r, "append"
    return ws.max_row + 1, "append"


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--payload", help="payload JSON 路径；省略则从 stdin 读")
    args = ap.parse_args()

    raw = Path(args.payload).read_text(encoding="utf-8") if args.payload else sys.stdin.read()
    try:
        payload = json.loads(raw)
    except json.JSONDecodeError as e:
        print(json.dumps(fail("schema_mismatch", f"payload 不是合法 JSON：{e}"), ensure_ascii=False))
        return 2

    wb_path = payload.get("workbook")
    if not wb_path or not os.path.exists(wb_path):
        print(json.dumps(fail("not_found", f"工作簿不存在：{wb_path}"), ensure_ascii=False))
        return 2

    lp = lock_path(wb_path)
    if lp.exists():
        print(json.dumps(fail("locked", f"检测到锁文件 {lp.name}，文件正被 Excel 占用"), ensure_ascii=False))
        return 3

    try:
        wb = openpyxl.load_workbook(wb_path)
    except PermissionError:
        print(json.dumps(fail("permission", "没有读权限，或被其他程序占用"), ensure_ascii=False))
        return 3

    sheet = payload.get("sheet", "每日总结")
    if sheet not in wb.sheetnames:
        print(json.dumps(fail("schema_mismatch", f"找不到工作表「{sheet}」，实际有：{wb.sheetnames}"), ensure_ascii=False))
        return 2

    ws = wb[sheet]
    header_a = str(ws.cell(row=2, column=1).value or "")
    header_p = str(ws.cell(row=2, column=16).value or "")
    if "日期" not in header_a or "评价" not in header_p:
        print(json.dumps(fail("schema_mismatch", f"表头不符：A2={header_a!r}，P2={header_p!r}"), ensure_ascii=False))
        return 2

    cells = payload.get("cells") or {}
    if "A" not in cells:
        print(json.dumps(fail("schema_mismatch", "cells 缺少 A（日期）"), ensure_ascii=False))
        return 2

    try:
        row, actual_mode = find_row(ws, payload.get("mode", "append"), payload.get("row"), cells["A"])
    except ValueError as e:
        print(json.dumps(fail("schema_mismatch", str(e)), ensure_ascii=False))
        return 2

    for col, value in cells.items():
        cell = ws[f"{col}{row}"]
        if col == "A":
            cell.number_format = "@"
            cell.value = str(value)
        elif isinstance(value, (int, float)):
            cell.value = value
        else:
            cell.value = value

    for col, formula in (payload.get("formulas") or {}).items():
        ws[f"{col}{row}"] = formula.replace("{row}", str(row))

    # 列样式：唯一来源 rules/format.md §1，不要在这里临时改
    for col, (code, bold) in format_spec.COLUMN_STYLES.items():
        cell = ws[f"{col}{row}"]
        cell.number_format = code
        cell.font = Font(name=format_spec.FONT_NAME, size=format_spec.FONT_SIZE, bold=bold)
        cell.alignment = Alignment(
            wrap_text=col in format_spec.WRAP_COLUMNS,
            vertical="center",
            horizontal=("center" if format_spec.horizontal_align(col) == format_spec.ALIGN_CENTER else "left"),
        )
    ws.row_dimensions[row].height = format_spec.ROW_HEIGHT

    fmt = payload.get("format") or {}
    if fmt.get("rowHeight"):
        ws.row_dimensions[row].height = fmt["rowHeight"]
    for col in fmt.get("wrap", []):
        ws[f"{col}{row}"].alignment = Alignment(
            wrap_text=True, vertical="center",
            horizontal=("center" if format_spec.horizontal_align(col) == format_spec.ALIGN_CENTER else "left"))
    for col in fmt.get("bold", []):
        ws[f"{col}{row}"].font = Font(name="微软雅黑", size=11, bold=True)
    for col, code in (fmt.get("numberFormat") or {}).items():
        ws[f"{col}{row}"].number_format = code

    try:
        wb.save(wb_path)
    except PermissionError:
        print(json.dumps(fail("permission", "保存失败：文件被占用或无写权限"), ensure_ascii=False))
        return 3

    wb2 = openpyxl.load_workbook(wb_path, data_only=False)
    ws2 = wb2[sheet]
    readback = {
        "A": ws2[f"A{row}"].value,
        "J": ws2[f"J{row}"].value,
        "K": ws2[f"K{row}"].value,
        "O": ws2[f"O{row}"].value,
    }
    if str(readback["A"]).strip() != str(cells["A"]).strip():
        print(json.dumps({**fail("verify_failed", "回读日期不一致"), "row": row, "readback": readback}, ensure_ascii=False))
        return 4

    expected_status = payload.get("status")
    if expected_status and str(readback["O"]).strip() != str(expected_status).strip():
        print(json.dumps({
            **fail("verify_failed", f"O 列回读为「{readback['O']}」，payload 是「{expected_status}」"),
            "row": row, "readback": readback,
        }, ensure_ascii=False))
        return 4

    out = {
        "ok": True,
        "adapter": "openpyxl",
        "row": row,
        "mode": actual_mode,
        "readback": readback,
    }
    if payload.get("checks") is not None:
        out["checks"] = payload["checks"]
    print(json.dumps(out, ensure_ascii=False, default=str))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
