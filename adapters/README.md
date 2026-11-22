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
  "cells": {
    "A": "2026.11.22",
    "B": 67.4,
    "C": 2013.3,
    "D": 102.3,
    "E": 57.0,
    "F": 270.3,
    "G": 1875,
    "H": 1992,
    "I": 694,
    "L": 7.32,
    "M": "有",
    "N": 12559,
    "O": "达标",
    "P": "5/5 达标；蛋白差 27.7，练后补 1 勺粉"
  },
  "formulas": {
    "J": "=IF($A{row}=\"\",\"\",H{row}+I{row})",
    "K": "=IF($A{row}=\"\",\"\",J{row}-C{row})"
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

### 返回

成功：

```json
{
  "ok": true,
  "adapter": "openpyxl",
  "row": 23,
  "readback": { "A": "2026.11.22", "J": 2686, "K": 672.7, "O": "达标" }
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
