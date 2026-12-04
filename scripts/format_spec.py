#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""写入格式的唯一来源：列样式 + P 列模板。

对应文档 rules/format.md。改这里必须同步改文档，并跑 selftest + format_check。
"""
from __future__ import annotations

import re

FONT_NAME = "微软雅黑"
FONT_SIZE = 11
ROW_HEIGHT = 120
# Excel 常量：xlCenter = -4108，xlLeft = -4131（别写反，写反就是左对齐）
ALIGN_CENTER = -4108
ALIGN_LEFT = -4131
ALIGN_MIDDLE = -4108

# 列 → (NumberFormat, 是否加粗)
COLUMN_STYLES: dict[str, tuple[str, bool]] = {
    "A": ("@", True),
    "B": ("0.00", False),
    "C": ("0.0", False),
    "D": ("0.0", False),
    "E": ("0.0", False),
    "F": ("0.0", False),
    "G": ("0", False),
    "H": ("0", False),
    "I": ("0", False),
    "J": ("0", False),
    "K": ("0", False),
    "L": ("General", False),
    "M": ("General", False),
    "N": ("0", False),
    "O": ("General", True),
    "P": ("General", False),
}

WRAP_COLUMNS = ("P",)

# 水平对齐：数值列居中，日期/判定/评价左对齐（与历史行一致）
CENTER_COLUMNS = tuple("BCDEFGHIJKLMN")
LEFT_COLUMNS = ("A", "O", "P")

def horizontal_align(col: str) -> int:
    return ALIGN_CENTER if col in CENTER_COLUMNS else ALIGN_LEFT

STATUS_VALUES = ("达标", "部分达标", "未达标", "数据不全")

# 模板从这一行起生效；更早的行是模板定稿前的历史写法，只校验单元格样式。
# 2026.11.14 及以前的判定是按当时的目标（1900/130/55/220）做的，
# 用现在的目标重写会改变已经定下的历史结论，所以文字不再改。
TEMPLATE_FROM_ROW = 17

_PCT = r"[+-]\d+\.\d%"
_STATUS = r"(?:达标|部分达标|未达标|达标\(仅[^()（）]+未达\))"

# P 列：{n}/5 {判定}：热量..(..%)、蛋白..、脂肪..、碳水..、钠..(剩/超..)。{尾}
# 或饮食未记模式：饮食未记（仅记体重与运动）：{训练}，{步数}步；K={总消耗}。{点评}
NOTE_TAIL_RE = re.compile(
    r"^(?:"
    r"(?P<score>[0-5])/5 (?P<status>" + _STATUS + r")："
    r"热量\d+\.\d\(" + _PCT + r"\)、"
    r"蛋白\d+\.\d\(" + _PCT + r"\)、"
    r"脂肪\d+\.\d\(" + _PCT + r"\)、"
    r"碳水\d+\.\d\(" + _PCT + r"\)、"
    r"钠\d+\((?:剩|超)\d+\)。"
    r"(?:"
    r"(?P<train>[^；。]*?)，(?P<steps>\d+)步；K=(?P<total>\d+)，缺口(?P<gap>[+-]\d+)。"
    r"|体重未报，消耗未算。"
    r")"
    r"|饮食未记（仅记体重与运动）：(?:"
    r"[^；。]*?，\d+步；K=\d+。"
    r"|体重未报，消耗未算。"
    r")"
    r")"
)


def judge_label(hits: int, failed: list[str]) -> str:
    """按五项命中数给判定文案；4/5 时点名唯一未达项。"""
    if hits >= 5:
        return "达标"
    if hits == 4:
        return "达标(仅" + "".join(failed) + "未达)"
    if hits == 3:
        return "部分达标"
    return "未达标"


def round_half_away(x: float) -> int:
    """四舍五入到整数，.5 远离零——和 Excel 显示一致。"""
    return int(x + 0.5) if x >= 0 else -int(-x + 0.5)


def note_match(text: str) -> re.Match[str] | None:
    """校验 P 列是否符合模板；点评部分允许自由追加。"""
    return NOTE_TAIL_RE.match(str(text or "").strip())
