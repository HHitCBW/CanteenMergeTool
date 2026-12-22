# -*- coding: utf-8 -*-
"""本地状态持久化模块：管理主题偏好、自定义分类词典与合并历史。"""
import json
import os
from pathlib import Path
from core.rules import CATS


def default_config_path() -> Path:
    root = Path(os.environ.get('APPDATA', str(Path.home()))) / 'CanteenMergeTool'
    root.mkdir(parents=True, exist_ok=True)
    return root / 'state.json'


class StateStore:
    def __init__(self, path: Path = None):
        self.path = Path(path) if path is not None else default_config_path()
        self.data = self._load()

    def _load(self) -> dict:
        base = {'theme': 'claude', 'dark': False, 'custom_rules': {}, 'history': []}
        if self.path.exists():
            try:
                loaded = json.loads(self.path.read_text(encoding='utf-8'))
                if isinstance(loaded, dict):
                    base.update(loaded)
            except Exception:
                pass
        return base

    def _save(self) -> None:
        try:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            self.path.write_text(json.dumps(self.data, ensure_ascii=False, indent=2), encoding='utf-8')
        except Exception:
            pass

    def snapshot(self) -> dict:
        return dict(self.data)

    def save_ui_pref(self, theme: str, dark: bool) -> None:
        self.data['theme'] = theme or 'claude'
        self.data['dark'] = bool(dark)
        self._save()

    def custom_rules(self) -> dict:
        return dict(self.data.get('custom_rules', {}))

    def set_custom_rule(self, name: str, cat: str) -> dict:
        name = (name or '').strip()
        if name and cat in CATS:
            self.data.setdefault('custom_rules', {})[name] = cat
            self._save()
        return self.custom_rules()

    def batch_save_rules(self, mapping: dict) -> dict:
        if isinstance(mapping, dict):
            rules = self.data.setdefault('custom_rules', {})
            for k, v in mapping.items():
                k = str(k).strip()
                if k and v in CATS:
                    rules[k] = v
            self._save()
        return self.custom_rules()

    def delete_custom_rule(self, name: str) -> dict:
        self.data.setdefault('custom_rules', {}).pop(name, None)
        self._save()
        return self.custom_rules()

    def append_history(self, record: dict, limit: int = 20) -> list:
        hist = self.data.setdefault('history', [])
        hist.insert(0, record)
        self.data['history'] = hist[:limit]
        self._save()
        return list(self.data['history'])
