# -*- coding: utf-8 -*-
"""兼容门面模块：聚合导出 core 子包的核心能力。"""
from core.rules import CATS, FIX, RULES, classify
from core.reader import read_source, sheet_date, to_xlsx_if_needed
from core.writer import merge, merge_with_stats

__all__ = [
    'CATS', 'FIX', 'RULES', 'classify',
    'sheet_date', 'to_xlsx_if_needed', 'read_source',
    'merge', 'merge_with_stats',
]
