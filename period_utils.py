# -*- coding: utf-8 -*-
"""期号滚动：2026年第137期是2026年最后一期，下一期为2027001。"""
import re


def next_period(period):
    s = str(period or "").strip()
    if s in ("2026137", "2026138"):
        return "2027001"
    m = re.fullmatch(r"(\d{4})(\d+)", s)
    if m:
        y = int(m.group(1))
        n = int(m.group(2))
        if y == 2026 and n >= 137:
            return "2027001"
        if n >= 999:
            return f"{y + 1}001"
        return f"{y}{n + 1:0{len(m.group(2))}d}"
    try:
        return str(int(s) + 1)
    except Exception:
        return s
