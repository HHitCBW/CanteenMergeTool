# -*- coding: utf-8 -*-
"""CanteenMergeTool v1.3.8-beta 核心引擎包：食堂合并 + 通用规则驱动分类。"""
from core.rules import CATS, FIX, RULES, classify
from core.reader import read_source, sheet_date, to_xlsx_if_needed
from core.writer import merge, merge_with_stats
from core.engine import ClassificationEngine, MatchResult
from core.profiles import ProfileManager, validate_profile
from core.general_io import inspect_excel, run_general_classification, export_general_classification

__all__ = [
    'CATS', 'FIX', 'RULES', 'classify',
    'sheet_date', 'to_xlsx_if_needed', 'read_source',
    'merge', 'merge_with_stats',
    'ClassificationEngine', 'MatchResult',
    'ProfileManager', 'validate_profile',
    'inspect_excel', 'run_general_classification', 'export_general_classification',
]
