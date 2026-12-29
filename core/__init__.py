# -*- coding: utf-8 -*-
"""CanteenMergeTool v1.3.9 核心引擎包：食堂合并 + 通用规则驱动分类 + 应用内更新。"""
from core.rules import CATS, FIX, RULES, classify, create_canteen_engine
from core.reader import detect_excel_format, read_source, sheet_date, to_xlsx_if_needed
from core.writer import merge, merge_with_stats
from core.engine import ClassificationEngine, MatchResult
from core.profiles import ProfileManager, validate_profile
from core.general_io import (
    build_preview_payload,
    export_general_classification,
    inspect_excel,
    run_general_classification,
)
from core.updater import check_for_updates, download_update_file, is_newer_version, parse_version

__all__ = [
    'CATS', 'FIX', 'RULES', 'classify', 'create_canteen_engine',
    'detect_excel_format', 'sheet_date', 'to_xlsx_if_needed', 'read_source',
    'merge', 'merge_with_stats',
    'ClassificationEngine', 'MatchResult',
    'ProfileManager', 'validate_profile',
    'inspect_excel', 'run_general_classification', 'build_preview_payload', 'export_general_classification',
    'parse_version', 'is_newer_version', 'check_for_updates', 'download_update_file',
]
