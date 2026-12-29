# -*- coding: utf-8 -*-
"""食堂品类兼容门面模块（v1.3.8-beta）。

底层复用通用规则引擎 core.engine + 内置 profiles/canteen.json，
对外保持 CATS / RULES / FIX / EXCLUDE_RULES / classify 100% 兼容旧签名。
"""
import json
from core.engine import ClassificationEngine, normalize_text, strip_brackets
from core.profiles import builtin_profiles_dir

CATS = ['蔬菜类', '肉类', '米面粮油调料类', '易耗品类', '水果酸奶酒水']


def _load_canteen_profile() -> dict:
    p = builtin_profiles_dir() / 'canteen.json'
    return json.loads(p.read_text(encoding='utf-8'))


_CANTEEN_PROFILE = _load_canteen_profile()

FIX = dict(_CANTEEN_PROFILE.get('exact_map', {}))
RULES = [(c['name'], list(c.get('keywords', []))) for c in _CANTEEN_PROFILE.get('categories', [])]
EXCLUDE_RULES = {c['name']: list(c.get('exclude', [])) for c in _CANTEEN_PROFILE.get('categories', [])}


def normalize_name(name: str) -> str:
    return normalize_text(name, lowercase=False, halfwidth=True)


def strip_remark(name: str) -> str:
    return strip_brackets(normalize_name(name))


def create_canteen_engine(history_map: dict, custom_rules: dict = None) -> ClassificationEngine:
    """构建可复用的食堂分类引擎实例（批量归类时复用，避免逐行重复初始化）。"""
    return ClassificationEngine(
        _CANTEEN_PROFILE,
        user_exact_map=custom_rules or {},
        history_map=history_map or {},
    )


def classify(name: str, history_map: dict, custom_rules: dict = None):
    """按优先级归类食堂品名：自定义词典 > 目标表历史映射 > 精确修正表 > 关键词规则。"""
    engine = create_canteen_engine(history_map, custom_rules=custom_rules)
    res = engine.classify_one(name)
    return res.category if res.status == 'matched' else None
