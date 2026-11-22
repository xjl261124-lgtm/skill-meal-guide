# 写入适配器

核心只产出**一行记录**（`schema/daily-record.schema.json`），写入由 adapter 负责。换 adapter 不影响结算结果。

## 1. 契约

### 输入 payload

```json
{
  "workbook": "C:/Users/me/Desktop/膳食记录.xlsx",
  "sheet": "每日总结",
  "mode": "append",
  "row": null,
  "status": "达标",
  "checks": [
    { "key": "kcal", "label": "热量", "value": 2124.0, "target": 2085, "dev": 0.0187, "ok": true, "kind": "ok" },
    { "key": "protein", "label": "蛋白", "value": 143.6, "target": 140, "dev": 0.0257, "ok": true, "kind": "ok" },
    { "key": "sodium", "label": "钠", "value": 1810.8, "target": 2300, "dev": null, "ok": true, "kind": "ok" }
  ],
  "cells": {
    "A": "2026.11.22",
    "B": 77.4,
    "C": 2124.0,
    "D": 143.6,
    "E": 67.1,
    "F": 221.2,
    "G": 1810.8,
    "H": 2103,
    "I": 590,
    "L": 5.0,
    "M": "有",
    "N": 8000,
    "O": "达标",
    "P": "5/5 达标；K=2693，缺口 569"
  },
  "formulas": {
    "J": "=IF(OR($A{row}=\"\",$H{row}=\"\"),\"\",H{row}+I{row})",
    "K": "=IF(OR($A{row}=\"\",$J{row}=\"\"),\"\",J{row}-C{row})"
  },
  "format": {
    "rowHeight": 120,
    "wrap": ["P"],
    "bold": ["A", "O"],
    "numberFormat": { "A": "@", "B": "0.00" }
  }
}
```

- `mode`：`append`（找第一个空行）或 `update`（按 `row` 或 A 列日期定位）
- `formulas` 里的 `{row}` 会被替换成实际行号
- `format` 全部可选
- `status` 用于写完断言 O 列：回读不一致返回 `verify_failed`
- `checks` 是五项判定明细，adapter 原样回传，便于复核「4/5 被写成部分达标」这类错

### 返回

成功：

```json
{
  "ok": true,
  "adapter": "openpyxl",
  "row": 23,
  "readback": { "A": "2026.11.22", "J": 2693, "K": 569, "O": "达标" },
  "checks": [
    { "key": "kcal", "label": "热量", "value": 2124.0, "target": 2085, "dev": 0.0187, "ok": true, "kind": "ok" }
  ]
}
```

失败：

```json
{
  "ok": false,
  "adapter": "openpyxl",
  "reason": "locked",
  "message": "检测到 ~$膳食记录.xlsx，文件正被 Excel 占用",
  "fallback": "tsv"
}
```

错误码：`not_found` / `schema_mismatch` / `locked` / `permission` / `verify_failed`。

## 2. 三个 adapter

| adapter | 命令 | 适用 | 代价 |
|---|---|---|---|
| openpyxl | `python adapters/xlsx_openpyxl.py --payload p.json` | 跨平台，表没开 | 保存时重写整个 xlsx |
| COM | `powershell -File adapters/xlsx_com.ps1 -PayloadPath p.json` | Windows + Excel 开着 | 只支持 Windows |
| TSV | `python adapters/tsv_stdout.py --payload p.json` | 任何情况 | 不写文件，用户自己粘 |

## 3. 底线

所有 adapter 都必须：

1. **不杀 Excel 进程**；
2. **不删 `~$` 锁文件**；
3. **不整本重建工作簿**（openpyxl 保存会重写 zip，但不重建表结构；不得删除/新增 sheet）；
4. 发现锁文件就返回 `locked`，把决定权交给用户；
5. 写完回读 A/J/K/O，不一致返回 `verify_failed`；
6. 失败不重试第二种写死的方式，直接降级 TSV。

## 4. 怎么选

```text
表关着，跨平台 → openpyxl
表开着，Windows → COM
表开着，但不是 Windows / 不想装依赖 → TSV
不确定 → 先 TSV，永远能成
```
