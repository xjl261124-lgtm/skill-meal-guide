#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""TSV 兜底适配器：不碰文件，输出可直接粘贴的一行。

用法：
    python adapters/tsv_stdout.py --payload row.json
    cat row.json | python adapters/tsv_stdout.py --header
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

ORDER = list("ABCDEFGHIJKLMNOP")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--payload", help="payload JSON 路径；省略则从 stdin 读")
    ap.add_argument("--header", action="store_true", help="同时输出列名")
    args = ap.parse_args()

    raw = Path(args.payload).read_text(encoding="utf-8") if args.payload else sys.stdin.read()
    payload = json.loads(raw)
    cells = payload.get("cells") or {}

    if args.header:
        names = {
            "A": "日期", "B": "体重", "C": "热量", "D": "蛋白", "E": "脂肪",
            "F": "碳水", "G": "钠", "H": "静息", "I": "运动", "J": "总消耗",
            "K": "缺口", "L": "跑步", "M": "力量", "N": "步数", "O": "状态", "P": "评价",
        }
        print("\t".join(names[c] for c in ORDER if c in cells))

    print("\t".join(str(cells[c]) for c in ORDER if c in cells))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
