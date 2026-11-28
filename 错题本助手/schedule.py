# -*- coding: utf-8 -*-
"""艾宾浩斯复习计划：录入当天算第 0 天，之后按「间隔天数」依次复习。"""

from datetime import date, timedelta

# 默认轻量版：第 1 / 3 / 7 / 15 天各复习一次
DEFAULT_INTERVALS = [1, 3, 7, 15]


def round_label(round_index: int, total: int) -> str:
    """轮次显示名，例如「第3次（累计第7天）」。"""
    return f"第{round_index}次复习"


def plan_dates(start: date, intervals=None) -> list:
    """返回 [(轮次序号, 计划日期), ...]，轮次从 1 开始。"""
    if not intervals:
        intervals = DEFAULT_INTERVALS
    out = []
    for idx, gap in enumerate(intervals, start=1):
        try:
            gap = int(gap)
        except (TypeError, ValueError):
            continue
        if gap <= 0:
            continue
        out.append((idx, start + timedelta(days=gap)))
    return out


def due_rounds(start: date, today: date, intervals=None) -> list:
    """截至 today，已经到期（含逾期）的所有复习轮次。"""
    return [(idx, d) for idx, d in plan_dates(start, intervals) if d <= today]


def total_rounds(intervals=None) -> int:
    return len(intervals or DEFAULT_INTERVALS)


def next_due(start: date, today: date, done_rounds: set, intervals=None):
    """下一个还没做的复习轮次，用于错题库里显示「下次复习」。"""
    for idx, d in plan_dates(start, intervals):
        if idx not in done_rounds:
            late = (today - d).days
            return idx, d, late
    return None
